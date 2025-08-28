VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmIndent 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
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
      _ExtentY        =   7064
   End
   Begin VB.Frame FrameProduct 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   6135
      Left            =   1200
      TabIndex        =   16
      Top             =   720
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
         Picture         =   "FrmIndent.frx":0000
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
         Picture         =   "FrmIndent.frx":0442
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
      Height          =   405
      Left            =   11340
      TabIndex        =   5
      Top             =   120
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "FrmIndent.frx":064C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330826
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
      Picture         =   "FrmIndent.frx":0BA6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330826
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   7200
      TabIndex        =   53
      Top             =   7080
      Visible         =   0   'False
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmIndent.frx":3740
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330826
   End
   Begin XButtons.XButton cmdgenerate 
      Height          =   465
      Left            =   8280
      TabIndex        =   56
      Top             =   7080
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmIndent.frx":3C9A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330826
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
      Height          =   375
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
Attribute VB_Name = "FrmIndent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mTempstock As String, mTempItemAddon As String, mTempAlloc As String, mtempAddon As String, Entrymode As String, mprefix As String, msrl As String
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
        Dim rsSTock As New ADODB.Recordset
        rsSTock.CursorLocation = adUseClient
        rsSTock.Open "Select * from " + mTempstock + " where sno = '" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If txtqty.text > rsSTock!Qty Then
            MsgBox "Entered Qty Grater then Workorder Qty", vbOKOnly + vbInformation, "Tfat ERP"
            txtqty.SetFocus
            Exit Sub
        End If
        If rsSTock.EOF <> True Then
            CnnDatabase.Execute "Delete From " + mTempstock + " Where SNo ='" + txtsno.text + "'"
            rsSTock.AddNew
            Call NullValueChange(rsSTock)
            rsSTock!YearCode = gYearcode
            If gSubtype = "IP" Then
                rsSTock!MainType = "PR"
            Else
                rsSTock!MainType = "IV"
            End If
            rsSTock!Type = gType
            rsSTock!Prefix = gPrefix
            rsSTock!srl = msrl
            rsSTock!Branch = gBranch
            rsSTock!Code = cmbitemcode.text
            rsSTock!sno = txtsno.text
            rsSTock!IndTo = FindValue("Select Code from Stores Where Name ='" + FrmIndent.CmbToStore.text + "'")
            rsSTock!Store = IIf(CmbFromStore.text <> "", FindValue("Select Code from Stores Where Name ='" + FrmIndent.CmbFromStore.text + "'"), "000001")
            rsSTock!Qty = Round(txtqty.text, 4)
            rsSTock!Qty2 = txtqty2.text
            rsSTock!Unit = lblunit.Caption
            If cmbunit2.Visible = True And cmbunit2.text <> "" Then rsSTock!Unit2 = cmbunit2.text
            rsSTock!PerUnit = lblunit.Caption
            rsSTock!Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
            rsSTock!Notinstock = 0
            rsSTock!zQty = Trim(Str(Val(txtqty.text)))
            rsSTock!Pending = Round(txtqty.text, 4)
            rsSTock!Authorise = "A01"
            rsSTock!Authids = gUser
            rsSTock!HWserial = gHWSerial
            rsSTock!HWserial2 = gHWSerial2
            rsSTock!FirstSNo = IIf(mRowSel = 1, 1, 0)
            rsSTock!WoNumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
            rsSTock!Docdate = DateDoc.mDocDate
            rsSTock!Inddate = DateDoc.mDocDate
            rsSTock!Reqfactor = 1
            rsSTock!ToBranch = gBranch
            rsSTock!zQty = rsSTock!Qty
            rsSTock!Prefix = gType + "     "
            rsSTock!Createdon = DateDoc.mDocDate
            rsSTock!ReqQty = rsSTock!Qty
            rsSTock!PerUnit = rsSTock!Unit
            If gCompany <> "SURAJ" Then
                rsSTock!IndNumber = txtIndent.text
            End If
            Call allocation.SaveData(rsSTock)
            rsSTock.Update
            rsSTock.Close
        End If
        Call griddataentrysetting("IndentRep", " from " + mTempstock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Indentstk.Store = stores.code Inner Join stores stores1 on INdentstk.indto = stores1.code  order by sno", Grid)
        FrameProduct.Visible = False
End Sub

Private Sub cmdaddon_Click()
    FrmAddon.Show vbModal
End Sub

Private Sub cmddiscard_Click()
    FrameProduct.Visible = False
End Sub

Private Sub CmdDlySchedule_Click()
     With FrmdelySchedule
        .Show vbModal
     End With
     Unload FrmdelySchedule
End Sub

Private Sub cmdexit_Click()
    'Unload Me
    Call tempfiledelete(mTempstock)
    Unload FrmIndent
    Unload frmmain
    Unload FrmItemAddon
    Unload FrmAddon
End Sub

Private Sub CmdGenerate_Click()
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
        CnnDatabase.Execute "Update " + mTempstock + " Set Indnumber = '" + msrl + "',MainType='PR',Subtype ='" + gSubtype + "',Srl = '" + msrl + "',Yearcode = '" + gYearcode + "',Type ='" + gType + "'"
    Else
        CnnDatabase.Execute "Update " + mTempstock + " Set Indnumber = '" + msrl + "',MainType='IV',Subtype ='" + gSubtype + "',Srl = '" + msrl + "',Yearcode = '" + gYearcode + "',Type ='" + gType + "'"
    End If
    
    CnnDatabase.Execute "Update " + mTempDelyAddon + " Set Srl = '" + msrl + "',Yearcode = '" + gYearcode + "',Type ='" + gType + "'"
    
    CnnDatabase.Execute "insert into IndentStk select * from " + mTempstock
    CnnDatabase.Execute "insert into DlySchedule select * from " + mTempDelyAddon
    
    If gSubtype = "IP" Then
        FrmAddon.SaveData gYearcode, "PR", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
        FrmItemAddon.SaveData gYearcode, "PR", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    Else
        FrmAddon.SaveData gYearcode, "IV", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
        FrmItemAddon.SaveData gYearcode, "IV", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    End If
    
    DeleteData mTempstock, ""
    DeleteData mTempAlloc, ""
    DeleteData mTempDelyAddon, ""
    DeleteData mTempItemAddon, ""
    
        Grid.Rows = 1
        Grid.Rows = 2
        Grid.FixedRows = 1
    txtWonumber.text = ""
End Function
Private Sub cmdprint_Click()
    printdoc.getdesigndata gSubtype
    printdoc.Top = (FrmIndent.Height - printdoc.Height) / 2
    printdoc.Left = (FrmIndent.Width - printdoc.Width) / 2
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
    DeleteData mTempstock, "", " Sno='" + mSno + "'"
    Call griddataentrysetting("IndentRep", " from " + mTempstock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Indentstk.Store = stores.code Inner Join stores stores1 on INdentstk.indto = stores1.code  order by sno", Grid)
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
    Dim rsSTock As New ADODB.Recordset
    Set rsSTock = Nothing
    rsSTock.CursorLocation = adUseClient
    rsSTock.Open "select * from " + mTempstock + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsSTock.EOF = False Then
        entrymodep = "Edit"
        Dim mFromGodown As String
        Dim mToGodown As String
        
        mFromGodown = FindValue("select name from stores where code='" + rsSTock!Store + "' and branch='" + gBranch + "'")
        mToGodown = FindValue("select name from stores where code='" + rsSTock!IndTo + "' and branch='" + gBranch + "'")
         
        cmbitemcode.text = rsSTock!Code
        Call allocation.GetData(cmbitemcode.text)
        
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbitemcode.text + "'")
        cmbitemcode_LostFocus
        cmbitemcode.Locked = True
        txtsno.text = rsSTock!sno
        ComboDataSelect cmbgodown, mFromGodown
        ComboDataSelect cmbgodownto, mToGodown
        Call txtqty.GetData(Abs(rsSTock!Qty))
        Call txtqty2.GetData(Abs(rsSTock!Qty2))
        'Call txtamt.GetData(rsStock!Amt)
        lblunit.Caption = rsSTock!Unit
        Call comboboxaddfromdata(cmbunit2, "Select ShortName From UnitMaster", "ShortName")
        ComboDataSelect cmbunit2, rsSTock!Unit2
        txtprodnarr.text = rsSTock!Narr
        txtprodwonumber.text = rsSTock!WoNumber
        Call allocation.editdata(rsSTock)
        
        FrameProduct.Top = (FrmIndent.Height - FrameProduct.Height) / 2
        FrameProduct.Left = (FrmIndent.Width - FrameProduct.Width) / 2
        FrameProduct.Visible = True
    End If
    rsSTock.Close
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
    If Val(txtqty2.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, mtype, mprefix, msrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, True)
End Sub

Private Sub txtqty2_LostFocus()
    If Val(txtqty.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, gType, gPrefix, gSrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
End Sub

Private Sub txtWonumber_DblClick()
     With frmpickdata
            If gCompany = "SURAJ" Then
                .mMultiSelect = False
                .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Inner Join WorkOrderStk b on A.Branch = B.Branch And A.YEarcode = B.YearCode And A.Type =B.Type And A.Prefix = B.Prefix And A.Srl = B.Srl And A.Sno = B.Sno " & _
                    " Where Right(A.Type,1)<>'L' And A.Pending <>0 and " & _
                    " b.Qty>isnull((Select SUM(Qty) from IndentStk where branch=a.Branch and WONumber=a.yearcode+a.Type+a.Prefix+a.sno+a.Srl),0) " & _
                    " order by a.docdate,a.type,a.srl,a.Sno"
                
                '.mRepCode = "PICKDATA - WORKORDER"
                .LblHeading.Caption = "Pick from Work Order"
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
                Dim rsSTock As New ADODB.Recordset
               ' DeleteData mTempStock, ""
                OpenRsAdd rsSTock, mTempstock, ""
                '00101042012WRK        000001'
                
                If Len(txtWonumber.text) <= 33 Then
                    OpenRsView rsData, "WorkOrderStk", "YearCode+Type+Prefix+Sno+Srl =" + txtWonumber.text + " and Qty>isnull((Select SUM(Qty) from IndentStk where WONumber=WorkorderStk.yearcode+WorkorderStk.Type+WorkorderStk.Prefix+WorkorderStk.sno+WorkorderStk.Srl),0) ", , "(select Name from itemmaster Where Code = Workorderstk.Code) as Name,* "
                Else
                    OpenRsView rsData, "WorkOrderStk", "YearCode+Type+Prefix+Sno+Srl in (" + txtWonumber.text + ") and Qty>isnull((Select SUM(Qty) from IndentStk where WONumber=WorkorderStk.yearcode+WorkorderStk.Type+WorkorderStk.Prefix+WorkorderStk.sno+WorkorderStk.Srl),0) ", , "(select Name from itemmaster Where Code = Workorderstk.Code) as Name,* "
                End If
                If rsData.EOF = False Then
                        rsData.MoveFirst
                    Do While rsData.EOF <> True
                        '
                        If mSno = "" Then
                            mSno = "00000"
                        End If
                        mSno = GetSnoIncrease(mSno, 5)
                        'mSno = FindValue("Select IsNull(Max(sno),'') from " + mTempStock)
                        'mSno = FindSno(mSno)
                        rsSTock.AddNew
                        Call NullValueChange(rsSTock)
                        rsSTock!YearCode = gYearcode
                        rsSTock!Subtype = gSubtype
                        If gSubtype = "IP" Then
                            rsSTock!MainType = "PR"
                        Else
                            rsSTock!MainType = "IV"
                        End If
                        rsSTock!Type = gType
                        rsSTock!Prefix = gPrefix
                        rsSTock!srl = msrl
                        rsSTock!sno = mSno
                        rsSTock!Branch = gBranch
                        rsSTock!Code = rsData!Code
                        rsSTock!Unit = rsData!Unit
                        Dim IndQty As String, IndQty2 As String
                        IndQty = ""
                        IndQty = FindValue("select Isnull(Sum(Qty),0) from IndentStk where Wonumber='" + rsData!YearCode + rsData!Type + rsData!Prefix + rsData!sno + rsData!srl + "'")
                        IndQty2 = FindValue("select Isnull(Sum(Qty2),0) from IndentStk where Wonumber='" + rsData!YearCode + rsData!Type + rsData!Prefix + rsData!sno + rsData!srl + "'")
                        
                        rsSTock!Qty = rsData!Qty - Val(IndQty)
                        rsSTock!Qty2 = rsData!Qty2 - Val(IndQty2)
                        
                        rsSTock!Pending = rsData!Qty
                        mFromStore = FindValue("Select Code From Stores Where Name = '" + CmbFromStore.text + "' and Branch = '" + gBranch + "'")
                        mToStore = FindValue("Select Code From Stores Where Name = '" + CmbToStore.text + "' and Branch = '" + gBranch + "'")
                        rsSTock!Store = mFromStore
                        rsSTock!IndTo = mToStore
                        rsSTock!Authids = gUser
                        rsSTock!Inddate = DateDoc.mDocDate
                        rsSTock!Docdate = DateDoc.mDocDate
                        rsSTock!HWserial = gHWSerial
                        rsSTock!HWserial2 = gHWSerial2
                        'ComboDataSelect cmbunit2, rsData!Unit2
                        rsSTock!Unit2 = rsData!Unit2
                        rsSTock!WoNumber = rsData!YearCode + rsData!Type + rsData!Prefix + rsData!sno + rsData!srl
                        rsSTock!Reqfactor = 1
                        rsSTock!zQty = rsSTock!Qty
                        rsSTock!Prefix = gType + "     "
                        rsSTock!Createdon = DateDoc.mDocDate
                        rsSTock!ReqQty = rsSTock!Qty
                        rsSTock!PerUnit = rsSTock!Unit
                        rsSTock!ToBranch = gBranch
                        For X = 0 To rsSTock.Fields.Count - 1
                            If Left(UCase(rsSTock.Fields(X).Name), 1) = "X" Then
                                For y = 0 To rsData.Fields.Count - 1
                                    If UCase(rsSTock.Fields(X).Name) = UCase(rsData.Fields(y).Name) Then
                                        rsSTock.Fields(X) = rsData.Fields(y)
                                    End If
                                Next
                            End If
                        Next
                        rsSTock.Update
                        'Next
                    rsData.MoveNext
                    Loop
                End If
                rsData.Close
                rsSTock.Close
            End If
     End With
     Unload frmpickdata
     Call griddataentrysetting("IndentRep", " from " + mTempstock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Indentstk.Store = stores.code Inner Join stores stores1 on INdentstk.indto = stores1.code  order by sno", Grid)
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
        mTempstock = TempFileCreate("IndentStk", "")
        mTempItemAddon = TempFileCreate("Addon@D", "")
        mTempDelyAddon = TempFileCreate("Dlyschedule", "")
        'mtempAddon
        mTempAlloc = tempfileallocation
        FrmdelySchedule.mTempDelyAddon = mTempDelyAddon
        FrmItemAddon.mtempAddon = mTempItemAddon
        
        FrmdelySchedule.msubtype = gSubtype
        FrmdelySchedule.mtype = gType
        FrmdelySchedule.mYearCode = gYearcode
        
        FrmItemAddon.msubtype = gSubtype
        FrmItemAddon.mtype = gType
        FrmAddon.msubtype = gSubtype
        FrmAddon.mtype = gType
        FrmAddon.SetData
       
        
        Call DateDoc.getdate(Date)
        Call griddataentrysetting("IndentRep", " from " + mTempstock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Stores.Branch = indentstk.BRanch and Indentstk.Store = stores.code Inner Join stores stores1 on Stores1.Branch = indentstk.BRanch and INdentstk.indto = stores1.code  order by sno", Grid)
        Grid.FixedRows = 1
        'Call comboboxaddfromdata(CmbType, "Select Code+'-'+Name as Type from DocTypes Where Subtype ='IP' And branch = '" + gBranch + "' and left(code,1)<>'%' order by code+'-'+Name", "")
        Call comboboxaddfromdata(CmbFromStore, "Select Name as Store from Stores Where Branch = '" + gBranch + "' Order by Name", "")
        Call comboboxaddfromdata(CmbToStore, "Select Name as Store from Stores Where Branch = '" + gBranch + "' Order by Name", "")
        Call comboboxaddfromdata(cmbgodown, "select name from stores where branch='" + gBranch + "' order by name", "name")
        Call comboboxaddfromdata(cmbgodownto, "select name from stores where branch='" + gBranch + "' " + IIf(mToStore <> "", " And Code in (" + mToStore + ")", "") + "   order by name", "name")
        defaultvariable
        
        Call comboboxaddfromdata(cmbissuedby, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
        Call comboboxaddfromdata(cmbissuedto, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
    
        If UCase(Entrymode) <> "ADD" Then GetDataEdit
End Sub
Private Function GetDataEdit()
    Dim rsSTock As New ADODB.Recordset
    rsSTock.CursorLocation = adUseClient
    rsSTock.Open "select * from IndentStk where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and  srl='" + gSrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsSTock.EOF = False Then
        rsSTock.MoveFirst
        Call FrmIndent.DateDoc.getdate(rsSTock!Docdate)
        txtsrl.text = msrl
        txtWonumber.text = rsSTock!WoNumber
        txtWonumber.Locked = True
        txtWonumber.Enabled = False
        mFromStore = FindValue("Select Name From Stores Where Code = '" + rsSTock!Store + "' and Branch = '" + gBranch + "'")
        mToStore = FindValue("Select Name From Stores Where Code = '" + rsSTock!IndTo + "' and Branch = '" + gBranch + "'")
                        
        ComboDataSelect CmbFromStore, mFromStore
        ComboDataSelect CmbToStore, mToStore
    End If
    rsSTock.Close
    CnnDatabase.Execute "insert into " + mTempstock + " select * from IndentStk where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "'"
    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * From Addon@D where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "'  And Srl='" + gSrl + "'"
    CnnDatabase.Execute "Insert into " + mTempDelyAddon + " Select * From DlySchedule where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "'  And Srl='" + gSrl + "'"
    
    FrmAddon.GetDataEdit
    FrmdelySchedule.GetData
    Call griddataentrysetting("IndentRep", " from " + mTempstock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code Inner JOin Stores on Stores.Branch = indentstk.BRanch and Indentstk.Store = stores.code Inner Join stores stores1 on Stores1.Branch = indentstk.BRanch and INdentstk.indto = stores1.code  order by sno", Grid)
    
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
            LblHeading.Caption = !Name + "-" + !Code
            If InStr(LblHeading.Caption, "..-") <> 0 Then mAutoTransfer = True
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
        DeleteData "IndentStk", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "'"
        DeleteData "Addon@D", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and  srl='" + gSrl + "'"
        DeleteData "AddonMR", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "'"
        DeleteData "DlySchedule", "", " yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and srl='" + gSrl + "'"
    End If
    cmdexit_Click
End Sub


Private Function PrintVoucher(xyearcode As String, xtype As String, xprefix As String, xsrl As String, xdesignname As String)
    Dim rsDocDesign As New ADODB.Recordset
    mtable = "stock"
    mTableStk = "stock"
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
        mBase1 = "Stock"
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
        msqlstr = msqlstr + " left outer join addon@D on addon@D.Branch=IndentStk.Branch and addon@D.yearcode=IndentStk.yearcode and addon@D.type=IndentStk.type and addon@D.prefix=IndentStk.prefix and addon@D.srl=IndentStk.srl And Addon@D.Sno = IndentStk.Sno "
        msqlstr = msqlstr + " where IndentStk.Branch='" + gBranch + "' And  IndentStk.yearcode='" + xyearcode + "' and IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "'"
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
        msqlstr = msqlstr + " left outer join addon@D on addon@D.Branch =IndentStk.Branch and addon@D.yearcode=IndentStk.yearcode and addon@D.type=IndentStk.type and addon@D.prefix=IndentStk.prefix and addon@D.srl=IndentStk.srl And Addon@D.Sno = IndentStk.Sno "
        'msqlstr = msqlstr + " where IndentStk.yearcode='" + xyearcode + "' and IndentStk.type='" + xtype + "' and IndentStk.prefix='" + xprefix + "' and IndentStk.srl='" + xsrl + "'  order by IndentStk.sno"
        'Added on 23-Dec-2011 By Ritesh
        msqlstr = msqlstr + " where IndentStk.Branch='" + gBranch + "' And  IndentStk.yearcode='" + xyearcode + "' and IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "'  " + IIf(gSubtype = "GT", " And IndentStk.Qty>0 ", "") + " order by IndentStk.sno"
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
        rsData.Open "select * from IndentStk where IndentStk.Branch='" + gBranch + "' And  yearcode='" + xyearcode + "' and  type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "' And Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    'Added on 23-Dec-2011 By Ritesh
    ElseIf gSubtype = "GT" And InStr(xdesignname, "BARCODE") = 0 Then
        rsData.Open "Select * from IndentStk where IndentStk.Branch='" + gBranch + "' And  IndentStk.yearcode='" + xyearcode + "' and  IndentStk.type='" + xtype + "' and IndentStk.prefix='" + xprefix + "' and IndentStk.srl='" + xsrl + "' And Qty>0 order by IndentStk.sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "Select * from IndentStk where IndentStk.Branch='" + gBranch + "' And IndentStk.yearcode='" + xyearcode + "' and  IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "' order by IndentStk.sno", CnnDatabase, adOpenStatic, adLockReadOnly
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
            msqlstr = msqlstr + " left outer join [addon@d] on addon@D.Branch='" + gBranch + "' ANd [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("YearCode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " where IndentStk.Branch='" + gBranch + "' And  IndentStk.yearcode='" + rsData.Fields("yearcode") + "' and  IndentStk.type='" + rsData.Fields("type") + "' and IndentStk.srl='" + rsData.Fields("srl") + "' and IndentStk.sno='" + rsData.Fields("sno") + "' order by IndentStk.sno"
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                mtop = 0
                
                PageBreak xyearcode, xtype, xprefix, xsrl, xdesignname
                
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from IndentStk"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=IndentStk.code"
                msqlstr = msqlstr + " left outer join [addon@d] on addon@D.Branch='" + gBranch + "' ANd [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
                msqlstr = msqlstr + " where  IndentStk.Branch='" + gBranch + "' And  IndentStk.yearcode='" + rsData.Fields("yearcode") + "' and  IndentStk.type='" + rsData.Fields("type") + "' and IndentStk.prefix='" + rsData.Fields("prefix") + "' and IndentStk.srl='" + rsData.Fields("srl") + "' and IndentStk.sno='" + rsData.Fields("sno") + "' order by IndentStk.sno"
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
        msqlstr = msqlstr + " left outer join addonmr on addonmr.Branch='" + gBranch + "' ANd addonmr.yearcode=IndentStk.yearcode and addonmr.type=IndentStk.type and addonmr.srl=IndentStk.srl"
        msqlstr = msqlstr + " left outer join addon@d on addon@D.Branch='" + gBranch + "' ANd addon@d.yearcode=IndentStk.yearcode and addon@d.type=IndentStk.type  and addon@d.srl=IndentStk.srl and addon@D.Sno=Indentstk.Sno"
        
        msqlstr = msqlstr + " where IndentStk.Branch='" + gBranch + "' and IndentStk.yearcode='" + xyearcode + "' and IndentStk.type='" + xtype + "'  and IndentStk.srl='" + xsrl + "' order by IndentStk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Sub PageBreak(xyearcode As String, xtype As String, xprefix As String, xsrl As String, xdesignname As String)
    Dim rsDocDesign As New ADODB.Recordset
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonGT on addonGt.yearcode=stock.yearcode and addonGT.type=stock.type and addonGT.prefix=stock.prefix and addonGT.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Sub

