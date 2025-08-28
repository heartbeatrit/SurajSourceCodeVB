VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmIndentMR 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7695
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11775
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   MousePointer    =   1  'Arrow
   ScaleHeight     =   7695
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   Begin SSLProd.printdoc printdoc 
      Height          =   3735
      Left            =   3720
      TabIndex        =   54
      Top             =   1680
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
   End
   Begin VB.Frame FrameProduct 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   6135
      Left            =   1080
      TabIndex        =   16
      Top             =   840
      Visible         =   0   'False
      Width           =   10215
      Begin VB.CommandButton CmdDlySchedule 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Dely Schedule"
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
         Left            =   1440
         Style           =   1  'Graphical
         TabIndex        =   57
         Tag             =   "PROD"
         Top             =   5520
         Width           =   1215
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
         Left            =   8040
         Picture         =   "FrmIndentMR.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   29
         Tag             =   "SAVE"
         Top             =   5520
         Width           =   975
      End
      Begin VB.ComboBox cmbissuedto 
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
         Left            =   6120
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Tag             =   "PROD"
         Top             =   2640
         Width           =   3615
      End
      Begin VB.ComboBox cmbgodownto 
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
         Left            =   1800
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Tag             =   "PROD"
         Top             =   2160
         Width           =   3255
      End
      Begin VB.ComboBox cmbissuedby 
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
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   26
         Tag             =   "PROD"
         Top             =   2640
         Width           =   3255
      End
      Begin VB.TextBox txtprodnarr 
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
         Height          =   480
         Left            =   1800
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   25
         Tag             =   "PROD"
         Top             =   4800
         Width           =   6735
      End
      Begin VB.ComboBox cmbitemname 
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
         Left            =   1800
         Sorted          =   -1  'True
         TabIndex        =   24
         Tag             =   "PROD"
         Top             =   1200
         Width           =   5415
      End
      Begin VB.ComboBox cmbitemcode 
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
         Left            =   1800
         Sorted          =   -1  'True
         TabIndex        =   23
         Tag             =   "PROD"
         Top             =   720
         Width           =   2655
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
         Left            =   9120
         Picture         =   "FrmIndentMR.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   22
         Tag             =   "SAVE"
         Top             =   5520
         Width           =   975
      End
      Begin VB.ComboBox cmbgodown 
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
         Left            =   1800
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Tag             =   "PROD"
         Top             =   1680
         Width           =   3255
      End
      Begin VB.TextBox txtsno 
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
         Height          =   350
         Left            =   1800
         TabIndex        =   20
         Tag             =   "PROD"
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton cmdprodaddon 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Products Addon"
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
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   19
         Tag             =   "PROD"
         Top             =   5520
         Width           =   1215
      End
      Begin VB.ComboBox cmbunit2 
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
         Left            =   3480
         TabIndex        =   18
         Tag             =   "PROD"
         Top             =   3240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtprodwonumber 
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
         TabIndex        =   17
         Tag             =   "PROD"
         Top             =   4320
         Width           =   4095
      End
      Begin SSLProd.allocation allocation 
         Height          =   1815
         Left            =   7440
         TabIndex        =   30
         Top             =   600
         Width           =   2655
         _ExtentX        =   4471
         _ExtentY        =   3413
      End
      Begin SSLProd.numtxt txtamt 
         Height          =   375
         Left            =   7200
         TabIndex        =   31
         Tag             =   "PROD"
         Top             =   3720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtper 
         Height          =   375
         Left            =   4680
         TabIndex        =   32
         Tag             =   "PROD"
         Top             =   3720
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtrate 
         Height          =   375
         Left            =   1800
         TabIndex        =   33
         Tag             =   "PROD"
         Top             =   3720
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtqty2 
         Height          =   375
         Left            =   7200
         TabIndex        =   34
         Tag             =   "PROD"
         Top             =   3240
         Visible         =   0   'False
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtconverter 
         Height          =   375
         Left            =   4680
         TabIndex        =   35
         Tag             =   "PROD"
         Top             =   3240
         Visible         =   0   'False
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
      End
      Begin SSLProd.numtxt txtqty 
         Height          =   375
         Left            =   1800
         TabIndex        =   36
         Tag             =   "PROD"
         Top             =   3240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
      End
      Begin VB.Label LblPending 
         BackStyle       =   0  'Transparent
         Caption         =   "Narration"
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
         Left            =   5880
         TabIndex        =   58
         Top             =   240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Shape Shape1 
         Height          =   6135
         Left            =   0
         Top             =   0
         Width           =   10215
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   10320
         Y1              =   5355
         Y2              =   5355
      End
      Begin VB.Label Label32 
         BackStyle       =   0  'Transparent
         Caption         =   "To"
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
         Left            =   5520
         TabIndex        =   52
         Top             =   2640
         Width           =   1455
      End
      Begin VB.Label labelqty 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty."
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
         Left            =   6360
         TabIndex        =   51
         Top             =   3240
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Value"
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
         Left            =   6360
         TabIndex        =   50
         Top             =   3720
         Width           =   1215
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "W.O.Number"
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
         Left            =   240
         TabIndex        =   49
         Top             =   4320
         Width           =   1335
      End
      Begin VB.Label Label30 
         BackStyle       =   0  'Transparent
         Caption         =   "Per"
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
         Left            =   3960
         TabIndex        =   48
         Top             =   3720
         Width           =   855
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Allocation"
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
         Left            =   7440
         TabIndex        =   47
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Issue By"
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
         Left            =   240
         TabIndex        =   46
         Top             =   2640
         Width           =   1215
      End
      Begin VB.Label lblTo 
         BackStyle       =   0  'Transparent
         Caption         =   "To "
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
         Left            =   240
         TabIndex        =   45
         Top             =   2160
         Width           =   1575
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Narration"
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
         Left            =   240
         TabIndex        =   44
         Top             =   4800
         Width           =   1095
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Rate"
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
         Left            =   240
         TabIndex        =   43
         Top             =   3720
         Width           =   1455
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Quantity"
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
         Left            =   240
         TabIndex        =   42
         Top             =   3240
         Width           =   1335
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "From Store"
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
         Left            =   240
         TabIndex        =   41
         Top             =   1680
         Width           =   1695
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Name"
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
         Left            =   240
         TabIndex        =   40
         Top             =   1200
         Width           =   1575
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Product"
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
         Left            =   240
         TabIndex        =   39
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label26 
         BackStyle       =   0  'Transparent
         Caption         =   "Serial No."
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
         Left            =   240
         TabIndex        =   38
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblunit 
         BackStyle       =   0  'Transparent
         Caption         =   ".."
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
         Left            =   4680
         TabIndex        =   37
         Top             =   720
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdProdEdit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Edit"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   6600
      Width           =   855
   End
   Begin VB.CommandButton cmdProdDelete 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Delete"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1815
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6600
      Width           =   855
   End
   Begin VB.TextBox txtsrl 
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
      Left            =   2280
      Locked          =   -1  'True
      TabIndex        =   12
      Top             =   1320
      Width           =   1455
   End
   Begin VB.ComboBox CmbToStore 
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
      Left            =   8040
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1320
      Width           =   3375
   End
   Begin VB.ComboBox CmbFromStore 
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
      Left            =   8040
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   840
      Width           =   3375
   End
   Begin VB.TextBox txtWonumber 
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
      Left            =   2280
      TabIndex        =   4
      Top             =   1800
      Width           =   3375
   End
   Begin SSLProd.datecontrol DateDoc 
      Height          =   375
      Left            =   2280
      TabIndex        =   1
      Top             =   840
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin XButtons.XButton cmdexit 
      Height          =   408
      Left            =   11340
      TabIndex        =   5
      Top             =   0
      Width           =   396
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "FrmIndentMR.frx":064C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   132396
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   3735
      Left            =   240
      TabIndex        =   7
      Top             =   2520
      Width           =   11295
      _ExtentX        =   19923
      _ExtentY        =   6588
      _Version        =   393216
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdaddon 
      Height          =   420
      Left            =   240
      TabIndex        =   15
      Top             =   7200
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   741
      ForeColor       =   0
      Caption         =   "&AddOn"
      Picture         =   "FrmIndentMR.frx":0BA6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   132396
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   8520
      TabIndex        =   53
      Top             =   7080
      Visible         =   0   'False
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmIndentMR.frx":3740
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   132396
   End
   Begin XButtons.XButton cmdgenerate 
      Height          =   465
      Left            =   9600
      TabIndex        =   56
      Top             =   7080
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmIndentMR.frx":3C9A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   132396
   End
   Begin VB.Shape Shape3 
      Height          =   7095
      Left            =   0
      Top             =   600
      Width           =   11775
   End
   Begin VB.Label LblHeading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label25"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   120
      TabIndex        =   55
      Top             =   120
      Width           =   915
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Srl"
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
      TabIndex        =   11
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "To Department"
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
      Height          =   375
      Left            =   6000
      TabIndex        =   10
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Work Order No"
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
      TabIndex        =   9
      Top             =   1800
      Width           =   1575
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "From Department"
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
      Left            =   6000
      TabIndex        =   8
      Top             =   840
      Width           =   2535
   End
   Begin VB.Label lblentrymode 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Label25"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   7800
      TabIndex        =   6
      Top             =   225
      Width           =   3255
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   615
      Left            =   0
      Top             =   0
      Width           =   11775
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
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
      TabIndex        =   0
      Top             =   840
      Width           =   1695
   End
End
Attribute VB_Name = "FrmIndentMR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mTempStock As String, mTempItemAddon As String, mTempAlloc As String, mtempaddon As String, Entrymode As String, mprefix As String, msrl As String
Public mFromStore As String, mToStore As String
Dim mdefprocess As String, mdefgodowncode As String, mdefgodowncodeto As String
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mBatch As String, mWoNo As String, msqlstr As String
    Public mTempDelyAddon As String
    'Public mTempItemAddon As String, mtempaddon As String



Private Sub allocation_GotFocus()
    If UCase(gUser) = "SUPER" And UCase(gEntrymode) = "EDIT" Then
         allocation.mAllocationCanEdit = "OD THK GRADE LENGTH SPEC NOI WFI"
    End If
End Sub

Private Sub allocation_LostFocus()
    If UCase(gUser) = "SUPER" And UCase(gEntrymode) = "EDIT" Then
         allocation.mAllocationCanEdit = "OD THK GRADE LENGTH SPEC NOI WFI"
    End If
End Sub


Private Sub allocation_Validate(Cancel As Boolean)
        If UCase(gUser) = "SUPER" And UCase(gEntrymode) = "EDIT" Then
            allocation.mAllocationCanEdit = "OD THK GRADE LENGTH SPEC NOI WFI"
        End If
End Sub

Private Sub cmbitemcode_LostFocus()
    FrmItemAddon.mItemCode = cmbitemcode.text
    FrmItemAddon.mSno = txtsno.text
    FrmItemAddon.SetData
    
    Dim mFindSecond As String
    mFindSecond = FindValue("select unit1code from unitconversion where code='" + cmbitemcode.text + "'")
    If mFindSecond <> "" Then
        Call comboboxaddfromdata(cmbunit2, "select unit1code from unitconversion where code='" + cmbitemcode.text + "'", "unit1code")
        txtconverter.Visible = True
        txtqty2.Visible = True
        labelqty.Visible = True
        cmbunit2.Visible = True
        cmbunit2.ListIndex = 0
    Else
        txtconverter.Visible = False
        txtqty2.Visible = False
        labelqty.Visible = False
        cmbunit2.Visible = False
    End If
End Sub

Private Sub cmdaccept_Click()
'        If FindValue("Select Count(*) From " + mTempDelyAddon + " Where QtyEqsn = '" + txtsno.text + "'") = 0 Then
'            MsgBox "Dear " + gUser + ", Delivery Schedule not entered", vbOKOnly + vbInformation
'            Exit Sub
'        End If
        
        Dim rsStock As New ADODB.Recordset
        
        If FindValue("Select isnull(Sno,'') From " + mTempDelyAddon + " Where Sno='" + txtsno.text + "'") = "" Then
            MsgBox "Delivery Schedule not entered", vbOKOnly + vbInformation, "Tfat ERP"
            txtqty.SetFocus
            Exit Sub
        End If
        
        rsStock.CursorLocation = adUseClient
        rsStock.Open "Select * from " + mTempStock + " where sno = '" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If txtqty.text > rsStock!Qty Then
            MsgBox "Entered Qty Grater then Workorder Qty", vbOKOnly + vbInformation, "Tfat ERP"
            txtqty.SetFocus
            Exit Sub
        End If
        
        If rsStock.EOF <> True Then
            CnnDatabase.Execute "Delete From " + mTempStock + " Where SNo ='" + txtsno.text + "'"
            rsStock.AddNew
            Call NullValueChange(rsStock)
            rsStock!YearCode = gYearcode
            If gSubtype = "IP" Then
                rsStock!MainType = "PR"
            Else
                rsStock!MainType = "IV"
            End If
            rsStock!Type = gType
            rsStock!Prefix = gPrefix
            rsStock!srl = msrl
            rsStock!Branch = gBranch
            rsStock!Code = cmbitemcode.text
            rsStock!Sno = txtsno.text
            rsStock!IndTo = FindValue("Select Code from Stores Where Name ='" + FrmIndentMR.CmbToStore.text + "'")
            rsStock!Store = IIf(CmbFromStore.text <> "", FindValue("Select Code from Stores Where Name ='" + FrmIndentMR.CmbFromStore.text + "'"), "000001")
            rsStock!Qty = Round(txtqty.text, 4)
            rsStock!Qty2 = txtqty2.text
            rsStock!unit = lblunit.Caption
            If cmbunit2.Visible = True And cmbunit2.text <> "" Then rsStock!Unit2 = cmbunit2.text
            rsStock!PerUnit = lblunit.Caption
            rsStock!Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
            rsStock!Notinstock = 0
            rsStock!zQty = Trim(Str(Val(txtqty.text)))
            'If UCase(gEntrymode) = "ADD" Then
            rsStock!Pending = Round(txtqty.text, 4)
            'End If
            rsStock!Authorise = "A01"
            rsStock!Authids = gUser
            rsStock!HWserial = gHWSerial
            rsStock!HWserial2 = gHWSerial2
            rsStock!FirstSNo = IIf(mRowSel = 1, 1, 0)
            rsStock!WoNumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
            rsStock!Docdate = DateDoc.mDocDate
            rsStock!Inddate = DateDoc.mDocDate
            rsStock!Reqfactor = 1
            rsStock!ToBranch = gBranch
            rsStock!zQty = rsStock!Qty
            rsStock!Prefix = gType + "     "
            rsStock!Createdon = DateDoc.mDocDate
            rsStock!ReqQty = rsStock!Qty
            rsStock!PerUnit = rsStock!unit
            If gCompany <> "SURAJ" Then
                rsStock!IndNumber = txtIndent.text
            End If
            'rsStock!Pending = Val(LblPending.Caption)
            rsStock!Pending = Val(txtqty.text) - Val(FindValue("Select Isnull(Sum(Qty),0) from Stock Where IndNumber ='" + rsStock!YearCode + rsStock!Type + rsStock!Prefix + rsStock!Sno + rsStock!srl + "'"))
            rsStock!Pending2 = Val(txtqty2.text) - Val(FindValue("Select Isnull(Sum(Qty2),0) from Stock Where IndNumber ='" + rsStock!YearCode + rsStock!Type + rsStock!Prefix + rsStock!Sno + rsStock!srl + "'"))
            Call allocation.SaveData(rsStock)
            rsStock.Update
            rsStock.Close
        End If
        Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Stores.Branch = indentStk.BRanch and  Indentstk.Store = stores.code Inner Join stores stores1 on Stores1.Branch = indentStk.BRanch and INdentstk.indto = stores1.code  order by sno", Grid)
        FrameProduct.Visible = False
End Sub

Private Sub cmdAddon_Click()
    FrmAddon.Show vbModal
End Sub

Private Sub cmddiscard_Click()
    FrameProduct.Visible = False
End Sub

Private Sub CmdDlySchedule_Click()
     With FrmdelySchedule
        .medit = gEntrymode
        .Show vbModal
     End With
     'Unload FrmdelySchedule
End Sub

Private Sub cmdExit_Click()
    'Unload Me
    Call tempfiledelete(mTempStock)
    
    Unload FrmdelySchedule
    
    Unload FrmItemAddon
    Unload FrmAddon
    Unload FrmIndentMR
    Unload frmmain
End Sub
Private Sub cmdGenerate_Click()
    If UCase(cmdgenerate.Caption) = "DELETE" Then
        DeleteTransaction
        Exit Sub
    End If
    If CmbFromStore.text = "" Then
        MsgBox "Dear " + gUser + ", Please select From Department", vbOKOnly + vbInformation
        CmbFromStore.SetFocus
        Exit Sub
    End If
    If CmbToStore.text = "" Then
        MsgBox "Dear " + gUser + ", Please select TO Department", vbOKOnly + vbInformation
        CmbToStore.SetFocus
        Exit Sub
    End If
    If Grid.Rows > 1 And Grid.TextMatrix(1, 6) = "" Then
        MsgBox "Dear " + gUser + ", No product detail entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim mRecordCheck As New ADODB.Recordset
    mRecordCheck.Open "Select Sno From " + mTempStock + "", CnnDatabase, adOpenStatic, adLockReadOnly
    If mRecordCheck.EOF <> True Then
        Do While mRecordCheck.EOF <> True
                If FindValue("Select isnull(Sno,'') From " + mTempDelyAddon + " Where Sno='" + mRecordCheck!Sno + "'") = "" Then
                        MsgBox "Delivery Schedule not entered", vbOKOnly + vbInformation, "Tfat ERP"
                       ' txtqty.SetFocus
                        Exit Sub
                End If
                
        
            mRecordCheck.MoveNext
        Loop
        
    End If
    mRecordCheck.Close
    
    If FrmAddon.CheckValidations() = False Then
         MsgBox "Addon not entered", vbOKOnly + vbInformation, "Tfat ERP"
    End If
    
'    If FindValue("Select Count(*) From " + mTempDelyAddon + "") < FindValue("Select Count(*) from " + mTempStock + "") Then
'        MsgBox "Dear " + gUser + ", Delivery Schedule not entered in some record", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    
    If UCase(Entrymode) = "ADD" Then
        mYearCode = gYearcode
        'mprefix = getprefix("M", DateDoc.mDocDate)
        mprefix = gPrefix
        mtype = gType
        txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from IndentStk where yearcode='" + mYearCode + "' and type='" + gType + "'")
        msrl = txtsrl.text
        If Len(txtsrl.text) < 6 Then txtsrl.text = PAD(txtsrl.text, 6, "0")
        Dim mStart As String, mEnd As String
        mStart = FindData("DocTypes", "LimitFrom", "Code='" + gType + "' and Branch='" + gBranch + "'")
        mEnd = FindData("DocTypes", "LimitTo", "Code='" + gType + "' and Branch='" + gBranch + "'")
        If Val(mStart) > Val(txtsrl.text) Then txtsrl.text = mStart
        'If gCompany <> "SURAJ" Then
        If mvauto = False Then
            txtsrl.text = ""
            With frmdocno
                .mtype = gType
                mprefix = gType + "     "
                .mprefix = mprefix
                .mtable = "IndentStk"
                .mDocDate = DateDoc.mDocDate
                .Show vbModal
                If .Tag <> "" Then
                    txtsrl.text = .Tag
                    If Val(txtsrl.text) < Val(msrl) Then txtsrl.text = mStart
                    msrl = txtsrl.text
                End If
            End With
            Unload frmdocno
        End If
        If txtsrl.text = "" Then
            Exit Sub
        Else
            SaveData
        End If
    Else
        SaveData
    End If
End Sub
Private Function SaveData()
    
    If UCase(gEntrymode) <> "ADD" Then
        DeleteData "IndentStk", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' and type='" + gType + "' and srl='" + msrl + "'"
        DeleteData "AddonMR", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' and type='" + gType + "' and srl='" + msrl + "'"
        DeleteData "Addon@D", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' And Branch='" + gBranch + "' and type='" + gType + "' and srl='" + msrl + "'"
        DeleteData "AddonIP", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' and type='" + gType + "'  and srl='" + msrl + "'"
        DeleteData "DlySchedule", "", " Branch='" + gBranch + "' And  yearcode='" + gYearcode + "' and type='" + gType + "' and srl='" + msrl + "'"
    End If
    
    If gSubtype = "IP" Then
        CnnDatabase.Execute "Update " + mTempStock + " Set Indnumber = '" + msrl + "',MainType='PR',Subtype ='" + gSubtype + "',Srl = '" + msrl + "',Yearcode = '" + gYearcode + "',Type ='" + gType + "'"
    Else
        CnnDatabase.Execute "Update " + mTempStock + " Set Indnumber = '" + msrl + "',MainType='IV',Subtype ='" + gSubtype + "',Srl = '" + msrl + "',Yearcode = '" + gYearcode + "',Type ='" + gType + "'"
    End If
    
    
    
    CnnDatabase.Execute "Update " + mTempDelyAddon + " Set Srl = '" + msrl + "',Yearcode = '" + gYearcode + "',Type ='" + gType + "'"
    
    CnnDatabase.Execute "insert into IndentStk select * from " + mTempStock
    CnnDatabase.Execute "insert into DlySchedule select * from " + mTempDelyAddon
    
    
    If gSubtype = "IP" Then
        FrmAddon.SaveData gYearcode, "PR", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
        FrmItemAddon.SaveData gYearcode, "PR", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    Else
        FrmAddon.SaveData gYearcode, "IV", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
        FrmItemAddon.SaveData gYearcode, "IV", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    End If
    
    DeleteData mTempStock, ""
    DeleteData mTempAlloc, ""
    DeleteData mTempDelyAddon, ""
    DeleteData mTempItemAddon, ""
    
    Grid.Rows = 1
    Grid.Rows = 2
    Grid.FixedRows = 1
    txtWonumber.text = ""
End Function
Private Sub cmdPrint_Click()
    printdoc.getdesigndata gSubtype
    printdoc.Top = (FrmIndentMR.Height - printdoc.Height) / 2
    printdoc.Left = (FrmIndentMR.Width - printdoc.Width) / 2
    printdoc.Visible = True
End Sub

Private Sub cmdprodaddon_Click()
    If cmbitemcode.text = "" Then
        MsgBox gSal + " Please select item code first", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    With FrmItemAddon
        .mItemCode = cmbitemcode.text
        .mSno = txtsno.text
        .SetData
        .mQty = Val(txtqty.text)
        .mqty2 = Val(txtqty2.text)
        .mAllocStr = allocation.AllocationValue
        .mAllocWithUpdate = ""
        .Show vbModal
        If .mUpdateQty <> 0 Then txtqty.text = .mUpdateQty
        If .mUpdateQty2 <> 0 Then txtqty2.text = .mUpdateQty2
        If .mAllocWithUpdate <> "" Then allocation.SetAllocationValue .mAllocWithUpdate
    End With
End Sub

Private Sub cmdProdDelete_Click()
    mSno = Grid.TextMatrix(Grid.RowSel, 6)
    DeleteData mTempStock, "", " Sno='" + mSno + "'"
    Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Stores.Branch = indentStk.BRanch and Indentstk.Store = stores.code Inner Join stores stores1 on Stores1.Branch = indentStk.BRanch and INdentstk.indto = stores1.code  order by sno", Grid)
End Sub

Private Sub cmdProdEdit_Click()
    'mRow = Grid.RowSel
    'mCol = Grid.ColSel
    'With FrmItemAddon
    '    .mItemCode = Grid.TextMatrix(mRow, 8)
    '    .mSno = Grid.TextMatrix(mRow, 5)
    '    .SetData
    '    .Show vbModal
    'End With
    mRowSel = Grid.RowSel
    mSno = Grid.TextMatrix(mRowSel, 6)
    If mSno = "" Then Exit Sub
    Dim rsStock As New ADODB.Recordset
    Set rsStock = Nothing
    rsStock.CursorLocation = adUseClient
    rsStock.Open "Select * from " + mTempStock + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        If rsStock!QtyEqsn <> "" Then
            MsgBox "Qty Already Adjusted can't Edit or delete", vbOKOnly + vbInformation
            Exit Sub
        End If
        entrymodep = "Edit"
        Dim mFromGodown As String
        Dim mToGodown As String
        
        mFromGodown = FindValue("select name from stores where code='" + rsStock!Store + "' and branch='" + gBranch + "'")
        mToGodown = FindValue("select name from stores where code='" + rsStock!IndTo + "' and branch='" + gBranch + "'")
         
        cmbitemcode.text = rsStock!Code
        Call allocation.GetData(cmbitemcode.text)
        
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbitemcode.text + "'")
        cmbitemcode_LostFocus
        cmbitemcode.Locked = True
        txtsno.text = rsStock!Sno
        ComboDataSelect cmbgodown, mFromGodown
        ComboDataSelect cmbgodownto, mToGodown
        Call txtqty.GetData(Abs(rsStock!Qty))
        Call txtqty2.GetData(Abs(rsStock!Qty2))
        'Call txtamt.GetData(rsStock!Amt)
        lblunit.Caption = rsStock!unit
        Call comboboxaddfromdata(cmbunit2, "Select ShortName From UnitMaster", "ShortName")
        ComboDataSelect cmbunit2, rsStock!Unit2
        txtprodnarr.text = rsStock!Narr
        txtprodwonumber.text = rsStock!WoNumber
        LblPending.Caption = rsStock!Pending
        Call allocation.EditData(rsStock)
        
        FrameProduct.Top = (FrmIndentMR.Height - FrameProduct.Height) / 2
        FrameProduct.Left = (FrmIndentMR.Width - FrameProduct.Width) / 2
        FrameProduct.Visible = True
    End If
    rsStock.Close
End Sub

Private Sub Grid_Click()
       ' Grid.ColWidth(Grid.ColSel) = 5000
End Sub

Private Sub printdoc1_printdoc()

End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
End Sub
Private Sub printdoc_printdoc()
    pointerglass
    Call PrintVoucher(gYearcode, gType, gPrefix, gSrl, printdoc.mdesignname)
    printdoc.Visible = False
    pointerdefault
End Sub

Private Sub txtqty_LostFocus()
    If Val(txtqty2.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, gType, mprefix, msrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, True)
End Sub

Private Sub txtqty2_LostFocus()
    If Val(txtqty.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, gType, gPrefix, gSrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
End Sub

Private Sub txtWonumber_DblClick()
     With frmpickdata
            If gCompany = "SURAJ" Then
                txtWonumber.text = ""
                .mMultiSelect = True
                .mRepStr = " from workorderstk as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Inner Join WorkOrder b on A.Branch = B.Branch And A.YEarcode = B.YearCode And A.Type =B.Type And A.Prefix = B.Prefix And A.Srl = B.Srl And A.ProcessCode = B.Sno " & _
                    " Left Join Addon@D D on B.Branch = D.Branch And B.Yearcode = D.YearCode And B.Type =D.Type And B.Prefix = D.Prefix And B.Sno = D.Sno And B.Srl = D.Srl " & _
                    " Where A.Branch='" + gBranch + "' And  Left(A.Authorise,1) = 'A' And Right(A.Type,1)<>'L' And B.Pending <>0 and D.F106 > 0 " & _
                    " a.yearcode+a.Type+a.Prefix+a.sno+ a.Srl not in (Select Wonumber from IndentStk Where branch=a.Branch and WONumber=a.Yearcode+a.type+a.prefix+a.srl) " & _
                    " " & _
                    " order by a.docdate,a.type,a.srl,a.Sno"
                
                '.mRepCode = "PICKDATA - WORKORDER"
                .lblheading.Caption = "Pick from Work Order"
                .Tag = "WorkOrder1"
                .Show vbModal
                txtWonumber.text = .Tag
                'txtWoNumber.text = Mid(txtWoNumber.text, 2, Val(Len(txtWoNumber.text) - 1))
            End If
            If .Tag <> "" Then
                Dim rsData As New ADODB.Recordset, mOrganiser As String
                Dim mSno As String
                txtWonumber.text = .Tag
                If Grid.Rows > 1 Then
                            If Grid.TextMatrix(1, 2) = "" Then
                                Grid.Rows = 1
                            End If
                End If
                Dim rsStock As New ADODB.Recordset
               ' DeleteData mTempStock, ""
                OpenRsAdd rsStock, mTempStock, ""
                '00101042012WRK        000001'
                
                 'Public Function OpenRsView(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, Optional ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
                
                If Len(txtWonumber.text) < 34 Then
                 'OpenRsView rsData, "WorkOrderStk", "WorkOrderstk.Branch='" + gBranch + "' And Left(WorkOrderStk.Authorise,1) = 'A' And WorkOrderStk.YearCode+WorkOrderstk.Type+WorkOrderstk.Prefix+WorkOrderstk.Srl =" + txtWonumber.text + "", "", "Yearcode,Type,Prefix,Srl,(select Name from itemmaster Where Code = Workorderstk.Code) as Name,Code,Unit,Sum(Qty) as Qty,Sum(Qty2) as Qty2,Xgrade,xSpec,Xwfi,xthk,xod,xlength,Unit2,xnoi "
                     rsData.Open "Select Yearcode,Type,Prefix,Srl,(select Name from itemmaster Where Code = Workorderstk.Code) as Name,Code,Unit,Sum(Qty) as Qty,Sum(Qty2) as Qty2,Xgrade,xSpec,Xwfi,xthk,xod,xlength,Unit2,xnoi fROM WorkorderStk where Workorderstk.Branch='" + gBranch + "' And  Left(WorkOrderStk.Authorise,1) = 'A' And YearCode+Type+Prefix+Sno+Srl = " + txtWonumber.text + "  Group BY  Yearcode,Type,Prefix,Srl,Code,Unit, Xgrade,xSpec,Xwfi,xthk,xod,xlength,Unit2,xnoi", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                Else
                 'OpenRsView rsData, "WorkOrderStk", "WorkOrderstk.Branch='" + gBranch + "' And Left(WorkOrderStk.Authorise,1) = 'A' And WorkOrderStk.YearCode+WorkOrderstk.Type+WorkOrderstk.Prefix+WorkOrderstk.Sno+WorkOrderstk.Srl in (" + txtWonumber.text + ")", "", "(select Name from itemmaster Where Code = Workorderstk.Code) as Name,Code,Unit,Qty as Qty,Qty2 as Qty2,Xgrade,xSpec,Xwfi,xthk,xod,xlength,Unit2,xnoi,YearCode,Type,Prefix,Sno,Srl "
                  '  OpenRsView rsData, "WorkOrderStk", "Left(WorkOrderStk.Authorise,1) = 'A' And YearCode+Type+Prefix+Sno+Srl in (" + txtWonumber.text + ") and Qty>isnull((Select SUM(Qty) from IndentStk where WONumber=WorkorderStk.yearcode+WorkorderStk.Type+WorkorderStk.Prefix+WorkorderStk.Srl),0) ", , "(select Name from itemmaster Where Code = Workorderstk.Code) as Name,Code,Unit,Sum(Qty) as Qty,Sum(Qty2) as Qty2,Xgrade,xSpec,Xwfi,xManual,xthk,xod,xlength,Unit2 "
                    rsData.Open "Select  Yearcode,Type,Prefix,Srl,(select Name from itemmaster Where Code = Workorderstk.Code) as Name,Code,Unit,Sum(Qty) as Qty,Sum(Qty2) as Qty2,Xgrade,xSpec,Xwfi,xthk,xod,xlength,Unit2,xnoi fROM WorkorderStk where Workorderstk.Branch='" + gBranch + "' And Left(WorkOrderStk.Authorise,1) = 'A' And YearCode+Type+Prefix+Sno+Srl in (" + txtWonumber.text + ")  Group By  Yearcode,Type,Prefix,Srl,Code,Unit, Xgrade,xSpec,Xwfi,xthk,xod,xlength,Unit2,xnoi", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                End If
                If rsData.EOF = False Then
                        rsData.MoveFirst
                    Do While rsData.EOF <> True
                        'mSno = GetSnoIncrease(mSno, 5)
                        mSno = FindValue("Select IsNull(Max(sno),'') from " + mTempStock)
                        If mSno = "" Then
                            mSno = "00000"
                        End If
                        mSno = GetSnoIncrease(mSno, 5)
                        rsStock.AddNew
                        Call NullValueChange(rsStock)
                        rsStock!YearCode = gYearcode
                        rsStock!SubType = gSubtype
                        If gSubtype = "IP" Then
                            rsStock!MainType = "PR"
                        Else
                            rsStock!MainType = "IV"
                        End If
                        rsStock!Type = gType
                        rsStock!Prefix = gPrefix
                        rsStock!srl = msrl
                        rsStock!Sno = mSno
                        rsStock!Branch = gBranch
                        rsStock!Code = rsData!Code
                        rsStock!unit = rsData!unit
                        Dim IndQty As String, IndQty2 As String
                        IndQty = ""
                        
                        Dim mWoQty As String, mWoQty2 As String
                        
                        mWoQty = FindValue("select Isnull(Sum(Qty),0) from Workorderstk where  BRanch='" + gBranch + "' And YearCode+Type+Prefix+Srl='" + rsData!YearCode + rsData!Type + rsData!Prefix + rsData!srl + "' and Code='" + rsData!Code + "' and xgrade = '" + rsData!xGrade + "' and xthk = '" + rsData!xThk + "'  and xod = '" + rsData!xOd + "'  and xLength = '" + rsData!xLength + "'")
                        mWoQty2 = FindValue("select Isnull(Sum(Qty2),0) from Workorderstk where  BRanch='" + gBranch + "' And YearCode+Type+Prefix+Srl='" + rsData!YearCode + rsData!Type + rsData!Prefix + rsData!srl + "' and Code='" + rsData!Code + "' and xgrade = '" + rsData!xGrade + "' and xthk = '" + rsData!xThk + "'  and xod = '" + rsData!xOd + "'  and xLength = '" + rsData!xLength + "'")
                        
                        IndQty = FindValue("select Isnull(Sum(Qty),0) from IndentStk where  BRanch='" + gBranch + "' And Wonumber='" + rsData!YearCode + rsData!Type + rsData!Prefix + rsData!srl + "' and Code='" + rsData!Code + "' and xgrade = '" + rsData!xGrade + "' and xthk = '" + rsData!xThk + "'  and xod = '" + rsData!xOd + "'  and xLength = '" + rsData!xLength + "'")
                        IndQty2 = FindValue("select Isnull(Sum(Qty2),0) from IndentStk where  BRanch='" + gBranch + "' And Wonumber='" + rsData!YearCode + rsData!Type + rsData!Prefix + rsData!srl + "' and Code='" + rsData!Code + "' and xgrade = '" + rsData!xGrade + "' and xthk = '" + rsData!xThk + "'  and xod = '" + rsData!xOd + "'  and xLength = '" + rsData!xLength + "'")
                        
                        'Dim mAddon As New ADODB.Recordset
                        'mAddon.Open "Select F106,F107 from Addon@D where Branch='" + gBranch + "' And YearCode='" + rsData!YearCode + "' And Type= '" + rsData!Type + "' And Prefix ='" + rsData!Prefix + "' And Sno='" + rsData!Sno + "' And Srl='" + rsData!srl + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                        'If mAddon.EOF <> True Then
                        '    IndQty = Val(mAdddon!F106)
                        '    IndQty2 = Val(mAdddon!F107)
                        'End If
                        'mAddon.Close
                        
                        rsStock!Qty = Val(mWoQty) - Val(IndQty)
                        rsStock!Qty2 = Val(mWoQty2) - Val(IndQty2)
                        rsStock!Pending = rsStock!Qty
                        
                        mFromStore = FindValue("Select Code From Stores Where Name = '" + CmbFromStore.text + "' and Branch = '" + gBranch + "'")
                        mToStore = FindValue("Select Code From Stores Where Name = '" + CmbToStore.text + "' and Branch = '" + gBranch + "'")
                        
                        rsStock!Store = mFromStore
                        rsStock!IndTo = mToStore
                        rsStock!Authids = gUser
                        rsStock!Inddate = DateDoc.mDocDate
                        rsStock!Docdate = DateDoc.mDocDate
                        rsStock!HWserial = gHWSerial
                        rsStock!HWserial2 = gHWSerial2
                        'ComboDataSelect cmbunit2, rsData!Unit2
                        rsStock!Unit2 = rsData!Unit2
                        rsStock!WoNumber = rsData!YearCode + rsData!Type + rsData!Prefix + rsData!srl
                        rsStock!Reqfactor = 1
                        rsStock!zQty = rsStock!Qty
                        rsStock!Prefix = gType + "     "
                        rsStock!Createdon = DateDoc.mDocDate
                        rsStock!ReqQty = rsStock!Qty
                        rsStock!PerUnit = rsStock!unit
                        rsStock!ToBranch = gBranch
                        rsStock!Pending = rsStock!Qty
                        For x = 0 To rsStock.Fields.Count - 1
                            If Left(UCase(rsStock.Fields(x).Name), 1) = "X" Then
                                For Y = 0 To rsData.Fields.Count - 1
                                    If UCase(rsStock.Fields(x).Name) = UCase(rsData.Fields(Y).Name) Then
                                        rsStock.Fields(x) = rsData.Fields(Y)
                                    End If
                                Next
                            End If
                        Next
                        rsStock.Update
                        'Next
                        'FrmItemAddon.mItemCode = rsData!Code
                        'FrmItemAddon.SetData
                        'FrmItemAddon.PickData
                    rsData.MoveNext
                    Loop
                End If
                rsData.Close
                rsStock.Close
            End If
     End With
     Unload frmpickdata
     
        CnnDatabase.Execute "Delete From " + mTempStock + " Where Qty=0"
        
     
     Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Stores.Branch = indentStk.BRanch and Indentstk.Store = stores.code Inner Join stores stores1 on Stores1.Branch = indentStk.BRanch and INdentstk.indto = stores1.code  order by sno", Grid)
     If Grid.Rows <= 1 Then Grid.Rows = 2
     Grid.FixedRows = 1
End Sub
Private Sub Form_Load()
        'frmmain.MousePointer = vbHourglass
        mtype = gType
        mYearCode = gYearcode
        
        
        
        
        DateDoc.periodcheck = "YES"
        mtype = gType
        mYearCode = gYearcode
        Entrymode = gEntrymode
        
        If UCase(Entrymode) = "ADD" Then
            lblentrymode.Caption = "Add Mode"
        ElseIf UCase(Entrymode) = "EDIT" Then
            lblentrymode.Caption = "Edit Mode"
        ElseIf UCase(Entrymode) = "PRINT" Then
            lblentrymode.Caption = "Print Mode"
        ElseIf UCase(Entrymode) = "DELETE" Then
            lblentrymode.Caption = "Delete Mode"
        End If
        If UCase(Entrymode) <> "ADD" Then
            msrl = gSrl
            mprefix = gPrefix
        End If
        formcenter Me
        mTempStock = TempFileCreate("IndentStk", "")
        mTempItemAddon = TempFileCreate("Addon@D", "")
        mTempDelyAddon = TempFileCreate("Dlyschedule", "")
        'mtempAddon
        mTempAlloc = tempfileallocation
        FrmdelySchedule.mTempDelyAddon = mTempDelyAddon
        FrmItemAddon.mtempaddon = mTempItemAddon
        
        FrmdelySchedule.msubtype = gSubtype
        FrmdelySchedule.mtype = gType
        FrmdelySchedule.mYearCode = gYearcode
        
        FrmItemAddon.msubtype = gSubtype
        FrmItemAddon.mtype = gType
        FrmAddon.msubtype = gSubtype
        FrmAddon.mtype = gType
        FrmAddon.SetData
       
        
        Call DateDoc.getdate(Date)
        Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Stores.Branch = indentStk.BRanch and Indentstk.Store = stores.code Inner Join stores stores1 on Stores1.Branch = indentStk.BRanch and INdentstk.indto = stores1.code  order by sno", Grid)
        Grid.FixedRows = 1
        'Call comboboxaddfromdata(CmbType, "Select Code+'-'+Name as Type from DocTypes Where Subtype ='IP' And branch = '" + gBranch + "' and left(code,1)<>'%' order by code+'-'+Name", "")
        Call comboboxaddfromdata(CmbFromStore, "Select Name as Store from Stores Where Branch = '" + gBranch + "' Order by Name", "")
        Call comboboxaddfromdata(CmbToStore, "Select Name as Store from Stores Where Branch = '" + gBranch + "' Order by Name", "")
        Call comboboxaddfromdata(cmbgodown, "select name from stores where branch='" + gBranch + "' order by name", "name")
        Call comboboxaddfromdata(cmbgodownto, "select name from stores where branch='" + gBranch + "' " + IIf(mToStore <> "", " And Code in (" + mToStore + ")", "") + "   order by name", "name")
        defaultvariable
        
        Call comboboxaddfromdata(cmbissuedby, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
        Call comboboxaddfromdata(cmbissuedto, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
        
        If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'IndentStk'  And COLUMN_NAME ='Pending2'") = "" Then
            CnnDatabase.Execute "Alter Table IndentStk Add Pending2 Money"
            CnnDatabase.Execute "Update IndentStk Set Pending2= 0 "
        End If
        If UCase(Entrymode) <> "ADD" Then GetDataEdit
End Sub
Private Function GetDataEdit()
    Dim rsStock As New ADODB.Recordset
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from IndentStk where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and  srl='" + gSrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        rsStock.MoveFirst
        Call FrmIndentMR.DateDoc.getdate(rsStock!Docdate)
        txtsrl.text = msrl
        txtWonumber.text = rsStock!WoNumber
        txtWonumber.Locked = True
        txtWonumber.Enabled = False
        mFromStore = FindValue("Select Name From Stores Where Code = '" + rsStock!Store + "' and Branch = '" + gBranch + "'")
        mToStore = FindValue("Select Name From Stores Where Code = '" + rsStock!IndTo + "' and Branch = '" + gBranch + "'")
        
        ComboDataSelect CmbFromStore, mFromStore
        ComboDataSelect CmbToStore, mToStore
        
    End If
    rsStock.Close
    CnnDatabase.Execute "insert into " + mTempStock + " select * from IndentStk where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "'"
    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * From Addon@D where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "'  And Srl='" + gSrl + "'"
    CnnDatabase.Execute "Insert into " + mTempDelyAddon + " Select * From DlySchedule where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "'  And Srl='" + gSrl + "'"
    
    If UCase(gEntrymode) = "PRINT" Then
    Else
        CnnDatabase.Execute "Update " + mTempStock + " Set QtyEqsn = (Select Top 1 YearCode+Type+Prefix+Sno+srl From Stock S Where Indnumber = " + mTempStock + ".YearCode+" + mTempStock + ".Type+" + mTempStock + ".Prefix+" + mTempStock + ".sno+" + mTempStock + ".Srl) "
    End If
    
    FrmAddon.GetDataEdit
    FrmdelySchedule.GetData
    Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Stores.Branch = indentStk.BRanch and Indentstk.Store = stores.code Inner Join stores stores1 on Stores1.Branch = indentStk.BRanch and INdentstk.indto = stores1.code  order by sno", Grid)
    
    If UCase(gEntrymode) = "DELETE" Then
        Grid.Enabled = False
        cmdProdEdit.Enabled = False
        cmdProdDelete.Enabled = False
        cmdgenerate.Caption = "Delete"
        Grid.Enabled = False
    End If
    
    If UCase(gEntrymode) = "PRINT" Then
        cmdgenerate.Enabled = False
        Grid.Enabled = False
        cmdProdEdit.Enabled = False
        cmdProdDelete.Enabled = False
        cmdPrint.Visible = True
        printdoc.getdesigndata gSubtype
        printdoc.Visible = True
    End If
    
End Function

Private Sub txtWonumber_GotFocus()
   ' MousePointer = vbDefault
End Sub
Private Function defaultvariable()
    Dim rsType As New ADODB.Recordset
    With rsType
        .CursorLocation = adUseClient
        .Open "Select * from Doctypes where code='" + gType + "' and ltrim(rtrim(branch))='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            mQtyLock = IIf(!LockQty = 0, False, True)
            lblheading.Caption = !Name + "-" + !Code
            If InStr(lblheading.Caption, "..-") <> 0 Then mAutoTransfer = True
            lblentrymode.Caption = gEntrymode + " Mode"
            mdefgodowncode = !DefaultStore
            mdefgodowncodeto = !DefaultStoreto
            ComboDataSelect CmbFromStore, FindValue("Select Isnull(Name,'') from Stores Where branch ='" + gBranch + "' And Code = '" + mdefgodowncode + "'")
            ComboDataSelect CmbToStore, FindValue("Select Isnull(Name,'') from Stores Where branch ='" + gBranch + "' And Code = '" + mdefgodowncodeto + "'")
            If !LockStore = True Then
                CmbFromStore.Enabled = False
                CmbToStore.Enabled = False
            Else
                CmbFromStore.Enabled = True
                CmbToStore.Enabled = True
            End If
        End If
        .Close
    End With
    mNegStock = GetNegStock(mNegStock)
End Function
Private Sub DeleteTransaction()
    Dim mDeleans As Integer
    mDeleans = MsgBox("Are you sure to Delete", vbYesNo)
    If mDeleans = vbYes Then
        Dim mUpdate As New ADODB.Recordset
        Dim m1 As New ADODB.Recordset
        
'        OpenRsChange mUpdate, "IndentStk", "Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "' Group By WoNumber ", "", "Sum(Abs(Qty)) as Qty,Sum(qty2) as Qty2,Wonumber"
'        If mUpdate.EOF = False Then
'          mUpdate.MoveFirst
'          Do While mUpdate.EOF <> True
'                Dim Oqty As String, OQty2 As String
'                Oqty = Val(mUpdate!Qty)
'                OQty2 = Val(mUpdate!Qty2)
'                CnnDatabase.Execute "Update WorkOrderStk Set Pending= Pending + " + Oqty + " Where Yearcode+Type+PRefix+Sno+srl = '" + mUpdate!WoNumber + "'"
'                CnnDatabase.Execute "Update WorkOrderStk Set Pending2= Pending2 + " + Oqty + " Where Yearcode+Type+PRefix+Sno+srl = '" + mUpdate!WoNumber + "'"
'                mUpdate.MoveNext
'          Loop
'        End If
'        mUpdate.Close
    
        
        DeleteData "IndentStk", "", " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "'"
        DeleteData "Addon@D", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and  srl='" + gSrl + "'"
        DeleteData "AddonMR", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "'"
        DeleteData "DlySchedule", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "'"
    End If
    cmdExit_Click
End Sub


Private Function PrintVoucher(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
    Dim rsDocDesign As New ADODB.Recordset
    mtable = "Indentstk"
    mTableStk = "Indentstk"
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        '04483 05585 09783 09798 14982
        '1     7     13    19    25
        '  ColHeader
        '         BodyStart
        '               ChargesHeader
        '                     Footer
        '                           End.
        mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
        mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
        mBase1 = "Indentstk"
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
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from IndentStk "
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=IndentStk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addon@D on  Addon@D.Branch = indentstk.Branch And  addon@D.yearcode=IndentStk.yearcode and addon@D.type=IndentStk.type and addon@D.prefix=IndentStk.prefix and addon@D.srl=IndentStk.srl And Addon@D.Sno = IndentStk.Sno "
        msqlstr = msqlstr + " where IndentStk.yearcode='" + xYearCode + "' and IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "'"
        msqlstr = msqlstr + " order by IndentStk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from IndentStk"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=IndentStk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addon@D on addon@D.yearcode=IndentStk.yearcode and addon@D.type=IndentStk.type and addon@D.prefix=IndentStk.prefix and addon@D.srl=IndentStk.srl And Addon@D.Sno = IndentStk.Sno "
        'msqlstr = msqlstr + " where IndentStk.yearcode='" + xyearcode + "' and IndentStk.type='" + xtype + "' and IndentStk.prefix='" + xprefix + "' and IndentStk.srl='" + xsrl + "'  order by IndentStk.sno"
        'Added on 23-Dec-2011 By Ritesh
        msqlstr = msqlstr + " where IndentStk.yearcode='" + xYearCode + "' and IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "'  " + IIf(gSubtype = "GT", " And IndentStk.Qty>0 ", "") + " order by IndentStk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Body Part Print
    Dim rsData As New ADODB.Recordset
    Dim mtop As Integer
    mbodylinetop = 0
    mtop = 0
    mxTop = 0
    mtopbody = 0
    rsData.CursorLocation = adUseClient
    If InStr(xdesignname, "BARCODE") <> 0 Then
        rsData.Open "select * from IndentStk where yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' And Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    'Added on 23-Dec-2011 By Ritesh
    ElseIf gSubtype = "GT" And InStr(xdesignname, "BARCODE") = 0 Then
        rsData.Open "Select * from IndentStk where IndentStk.yearcode='" + xYearCode + "' and  IndentStk.type='" + xtype + "' and IndentStk.prefix='" + xPrefix + "' and IndentStk.srl='" + xsrl + "' And Qty>0 order by IndentStk.sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "Select * from IndentStk where IndentStk.yearcode='" + xYearCode + "' and  IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "' order by IndentStk.sno", CnnDatabase, adOpenStatic, adLockReadOnly
        'rsData.Open "select * from IndentStk where yearcode='" + xyearcode + "' and  type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "' And Qty > 0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            msqlstr = " from IndentStk"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=IndentStk.code"
            msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("YearCode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " where  IndentStk.yearcode='" + rsData.Fields("yearcode") + "' and  IndentStk.type='" + rsData.Fields("type") + "' and IndentStk.srl='" + rsData.Fields("srl") + "' and IndentStk.sno='" + rsData.Fields("sno") + "' order by IndentStk.sno"
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                mtop = 0
                
                PageBreak xYearCode, xtype, xPrefix, xsrl, xdesignname
                
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from IndentStk"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=IndentStk.code"
                msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
                msqlstr = msqlstr + " where  IndentStk.yearcode='" + rsData.Fields("yearcode") + "' and  IndentStk.type='" + rsData.Fields("type") + "' and IndentStk.prefix='" + rsData.Fields("prefix") + "' and IndentStk.srl='" + rsData.Fields("srl") + "' and IndentStk.sno='" + rsData.Fields("sno") + "' order by IndentStk.sno"
                'transferintextfile msqlstr
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            Else
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            End If
            If blanktext = False Then mtop = mtop + mtopbody
            'Base1 Print
            rsData.MoveNext
            If mxTop <> 0 Then
                If mtop < mxTop Then
                    mtop = mxTop
                Else
                    mxTop = mtop
                End If
            End If
        Loop
        rsDocDesign.Close
    End If
    rsData.Close
    
    lastpage = True
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from IndentStk"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=IndentStk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmr on addonmr.yearcode=IndentStk.yearcode and addonmr.type=IndentStk.type and addonmr.srl=IndentStk.srl"
        msqlstr = msqlstr + " left outer join addon@d on addon@d.yearcode=IndentStk.yearcode and addon@d.type=IndentStk.type  and addon@d.srl=IndentStk.srl and addon@D.Sno=Indentstk.Sno"
        
        msqlstr = msqlstr + " where IndentStk.yearcode='" + xYearCode + "' and IndentStk.type='" + xtype + "'  and IndentStk.srl='" + xsrl + "' order by IndentStk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Sub PageBreak(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
    Dim rsDocDesign As New ADODB.Recordset
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from IndentStk"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=IndentStk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonMR on AddonMr.Branch = indentstk.Branch And addonMR.yearcode=indentstk.yearcode and addonMR.type=indentstk.type and addonMR.prefix=indentstk.prefix and addonMR.srl=indentstk.srl"
        msqlstr = msqlstr + " where Indentstk.Branch ='" + gBranch + "' And indentstk.yearcode='" + xYearCode + "' and indentstk.type='" + xtype + "' and indentstk.prefix='" + xPrefix + "' and indentstk.srl='" + xsrl + "' order by indentstk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from Indentstk"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=INdentstk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonMR on  AddonMr.Branch = indentstk.Branch And AddonMR.yearcode=INdentstk.yearcode and AddonMR.type=INdentstk.type and AddonMR.prefix=INdentstk.prefix and AddonMR.srl=INdentstk.srl"
        msqlstr = msqlstr + " where Indentstk.BRanch ='" + gBranch + "' And  INdentstk.yearcode='" + xYearCode + "' and INdentstk.type='" + xtype + "' and INdentstk.prefix='" + xPrefix + "' and INdentstk.srl='" + xsrl + "' order by INdentstk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from INdentstk"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=INdentstk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonMR on  AddonMr.Branch = indentstk.Branch And AddonMR.yearcode=INdentstk.yearcode and AddonMR.type=INdentstk.type and AddonMR.prefix=INdentstk.prefix and AddonMR.srl=INdentstk.srl"
        msqlstr = msqlstr + " where Indentstk.Branch='" + gBranch + "' and  INdentstk.yearcode='" + xYearCode + "' and INdentstk.type='" + xtype + "' and INdentstk.prefix='" + xPrefix + "' and INdentstk.srl='" + xsrl + "' order by INdentstk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Sub

