VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmIndent 
   BackColor       =   &H8000000B&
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
      Left            =   3960
      TabIndex        =   54
      Top             =   1560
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
      Left            =   840
      TabIndex        =   16
      Top             =   1080
      Visible         =   0   'False
      Width           =   10215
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
         Enabled         =   0   'False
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
         Locked          =   -1  'True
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
         Caption         =   "Indent No"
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
      ContainerID     =   1705208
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
      Top             =   7080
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
      ContainerID     =   1705208
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   8160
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
      ContainerID     =   1705208
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   10350
      TabIndex        =   55
      Top             =   7080
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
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
      ContainerID     =   1705208
   End
   Begin XButtons.XButton cmdGenerate 
      Height          =   465
      Left            =   9240
      TabIndex        =   56
      Top             =   7080
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmIndent.frx":41F4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1705208
   End
   Begin VB.Label LblHeading 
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
      Left            =   120
      TabIndex        =   57
      Top             =   120
      Width           =   9975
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
      Caption         =   "Indent No"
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
Dim mTempStock As String, mTempItemAddon As String, mTempAlloc As String, Entrymode As String, mprefix As String, msrl As String
Public mFromStore As String, mToStore As String
Public mDefGodown As String, mDefGodownto As String
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mBatch As String, mWoNo As String, msqlstr As String
    Public mTempDelyAddon As String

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
        Dim rsStock As New ADODB.Recordset
        rsStock.CursorLocation = adUseClient
        rsStock.Open "Select * from " + mTempStock + " where sno = '" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If rsStock.EOF <> True Then
            CnnDatabase.Execute "Delete From " + mTempStock + " Where SNo ='" + txtsno.text + "'"
            rsStock.AddNew
            Call NullValueChange(rsStock)
            rsStock!Yearcode = gYearcode
            If gSubtype = "MR" Then
                rsStock!MainType = "IV"
            Else
                rsStock!MainType = "IP"
            End If
            rsStock!Type = gType
            rsStock!Prefix = gPrefix
            rsStock!srl = msrl
            rsStock!Branch = gBranch
            rsStock!Code = cmbitemcode.text
            rsStock!sno = txtsno.text
            rsStock!IndTo = FindValue("Select Code from Stores Where Name ='" + FrmIndent.CmbToStore.text + "'")
            rsStock!Store = IIf(CmbFromStore.text <> "", FindValue("Select Code from Stores Where Name ='" + FrmIndent.CmbFromStore.text + "'"), "000001")
            rsStock!Qty = Round(txtqty.text, 4)
            rsStock!Qty2 = txtqty2.text
            rsStock!unit = lblunit.Caption
            If cmbunit2.Visible = True And cmbunit2.text <> "" Then rsStock!Unit2 = cmbunit2.text
            rsStock!PerUnit = lblunit.Caption
            rsStock!Narr = IIf(txtprodnarr.text <> "", txtprodnarr.text, "")
            rsStock!notinstock = 0
            rsStock!zQty = Trim(Str(Val(txtqty.text)))
            rsStock!Pending = Round(txtqty.text, 4)
            rsStock!authorise = "A01"
            rsStock!authids = gUser
            rsStock!hwserial = gHWSerial
            rsStock!hwserial2 = gHWSerial2
            rsStock!FirstSNo = IIf(mRowSel = 1, 1, 0)
            rsStock!Wonumber = IIf(txtprodwonumber.text <> "", txtprodwonumber.text, "")
            rsStock!Docdate = DateDoc.mDocDate
            rsStock!Inddate = DateDoc.mDocDate
           ' If gCompany <> "SURAJ" Then
            rsStock!IndNumber = txtprodwonumber.text
            'End If
            Call allocation.SaveData(rsStock)
            rsStock.Update
        rsStock.Close
        End If
        Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code inner Join Stores on Indentstk.branch=stores.Branch and IndentStk.Store = Stores.Code Inner Join Stores Stores1 on Indentstk.branch=stores1.Branch and IndentStk.IndTo = Stores1.Code order by sno", Grid)
        FrameProduct.Visible = False
End Sub

Private Sub cmdaddon_Click()
    FrmAddon.Show vbModal
End Sub

Private Sub cmddiscard_Click()
    FrameProduct.Visible = False
End Sub

Private Sub cmdexit_Click()
    'Unload Me
    Call tempfiledelete(mTempStock)
    Unload frmmain
    Unload FrmItemAddon
    Unload FrmAddon
End Sub

Private Sub DeleteTransaction()
    With CnnDatabase
        .BeginTrans
        '.Execute "Update OrdersStk set Pending=Qty-IsNull((Select sum(Qty) from Stock where OrdNumber='" + TxtOrdNumber.text + "'),0) " _
        '    & "where YearCode='" + Left(TxtOrdNumber.text, 11) + "' And Type='" + Mid(TxtOrdNumber.text, 12, 3) + "' and Prefix='" + Mid(TxtOrdNumber.text, 15, 8) + "' And Sno='" + Mid(TxtOrdNumber.text, 23, 5) + "' And Srl='" + Right(TxtOrdNumber.text, 6) + "'"
        .Execute "Update Indentstk set Pending = 0 Where Branch ='" + gBranch + "' and YearCode+Type+Prefix+Sno+Srl in (Select IndNumber From " + mTempStock + ")"
        .Execute "Delete From Indentstk Where Branch='" + gBranch + "' and YearCode='" + gYearcode + "' and Type='" + gType + "' and Srl='" + gSrl + "'"
    .CommitTrans
    End With
    cmdexit_Click
End Sub

Private Sub CmdGenerate_Click()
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
    
    If UCase(cmdGenerate.Caption) = "DELETE" Then
        DeleteTransaction
    End If
    
    If UCase(Entrymode) = "ADD" Then
        mYearCode = gYearcode
        'mprefix = getprefix("M", DateDoc.mDocDate)
        mprefix = gPrefix
        mtype = gType
        txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from IndentStk where Branch='" + gBranch + "' and  yearcode='" + mYearCode + "' and type='" + gType + "'")
        msrl = Right(txtsrl.text, 3)
    End If
    
    CnnDatabase.Execute "Update " + mTempStock + " Set Branch='" + gBranch + "',Subtype ='" + gSubtype + "',Srl = '" + msrl + "',Yearcode = '" + mYearCode + "',Type ='" + mtype + "'"
    CnnDatabase.Execute "insert into IndentStk select * from " + mTempStock
    CnnDatabase.Execute "Update Indentstk set Pending = 0 Where Branch ='" + gBranch + "' and YearCode+Type+Prefix+Sno+Srl in (Select IndNumber From " + mTempStock + ")"
    
    
    If gSubtype = "IP" Then
        FrmAddon.SaveData gYearcode, "PR", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
        FrmItemAddon.SaveData gYearcode, "PR", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    Else
        FrmAddon.SaveData gYearcode, "IV", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
        FrmItemAddon.SaveData gYearcode, "IV", gSubtype, gType, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.mDate)
    End If
    
    DeleteData mTempStock, ""
    
    Grid.Rows = 1
    Grid.Rows = 2
    Grid.FixedRows = 1
    txtWonumber.text = ""
    Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code inner Join Stores on Indentstk.branch=stores.Branch and IndentStk.Store = Stores.Code Inner Join Stores Stores1 on Indentstk.branch=stores1.Branch and IndentStk.IndTo = Stores1.Code order by sno", Grid)
End Sub

 

Private Sub cmdprint_Click()
    printdoc.getdesigndata gSubtype
    printdoc.Top = (FrmMfg.Height - printdoc.Height) / 2
    printdoc.Left = (FrmMfg.Width - printdoc.Width) / 2
    printdoc.Visible = True
    Unload Me
    Unload frmmain
End Sub

Private Function PrintVoucher(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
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
        mBase1 = "ordersstk"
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
        msqlstr = " from Indentstk  "
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=indentstk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonMR on AddonMR.yearcode=indentstk.yearcode and AddonMR.type=indentstk.type and AddonMR.prefix=indentstk.prefix and AddonMR.srl=indentstk.srl"
        msqlstr = msqlstr + " where indentstk.yearcode='" + xYearCode + "' and indentstk.type='" + xtype + "' and indentstk.prefix='" + xPrefix + "' and indentstk.srl='" + xsrl + "' And Qty>0 order by indentstk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from indentstk "
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=indentstk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonMR on AddonMR.yearcode=indentstk.yearcode and AddonMR.type=indentstk.type and AddonMR.prefix=indentstk.prefix and AddonMR.srl=indentstk.srl"
        msqlstr = msqlstr + " where indentstk.yearcode='" + xYearCode + "' and indentstk.type='" + xtype + "' and indentstk.prefix='" + xPrefix + "' and indentstk.srl='" + xsrl + "' order by indentstk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Body Part Print
    Dim rsData As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    Dim mtop As Integer
    mbodylinetop = 0
    mtop = 0
    mxTop = 0
    mtopbody = 0
    rsData.CursorLocation = adUseClient
    If gCompany = "SURAJ" Then
        rsData.Open "select * from indentStk  where yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "select * from indentStk  where yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' And indentstk.Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            msqlstr = " from indentStk "
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=indentstk.code"
            msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " where  indentstk.yearcode='" + rsData.Fields("yearcode") + "' and  indentstk.type='" + rsData.Fields("type") + "' and indentstk.prefix='" + rsData.Fields("prefix") + "' and indentstk.srl='" + rsData.Fields("srl") + "' and indentstk.sno='" + rsData.Fields("sno") + "'  order by indentstk.sno"
            
            'If (mtop + mBodyTop) >= mBodyBottom Then
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                'rsDocDesign1.Close
                mtop = 0
                PageBreak xdesignname, xYearCode, xtype, xPrefix, xsrl
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from indentStk "
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=indentstk.code"
                msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode='" + rsData.Fields("YearCode") + "' And[addon@d].type='" + rsData.Fields("Type") + "'  And [addon@d].Srl='" + rsData.Fields("Srl") + "' And [addon@d].sno='" + rsData.Fields("Sno") + "'"
                msqlstr = msqlstr + " where  indentstk.yearcode='" + rsData.Fields("yearcode") + "' and  indentstk.type='" + rsData.Fields("type") + "' and indentstk.prefix='" + rsData.Fields("prefix") + "' and indentstk.srl='" + rsData.Fields("srl") + "' and indentstk.sno='" + rsData.Fields("sno") + "' order by indentstk.sno"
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
        msqlstr = " from indentStk "
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=indentstk.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonMR on AddonMR.yearcode=indentstk.yearcode and AddonMR.type=indentstk.type and AddonMR.prefix=indentstk.prefix and AddonMR.srl=indentstk.srl"
        msqlstr = msqlstr + " where indentstk.yearcode='" + xYearCode + "' and indentstk.type='" + xtype + "' and indentstk.prefix='" + xPrefix + "' and indentstk.srl='" + xsrl + "' order by indentstk.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function



Private Function PrintVoucherOld(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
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
        msqlstr = msqlstr + " where Indentstk.branch='" + gBranch + "' and  IndentStk.yearcode='" + xYearCode + "' and IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "'"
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
        msqlstr = msqlstr + " left outer join addon@D on Addon@D.Branch = indentstk.Branch And addon@D.yearcode=IndentStk.yearcode and addon@D.type=IndentStk.type and addon@D.prefix=IndentStk.prefix and addon@D.srl=IndentStk.srl And Addon@D.Sno = IndentStk.Sno "
        'msqlstr = msqlstr + " where IndentStk.yearcode='" + xyearcode + "' and IndentStk.type='" + xtype + "' and IndentStk.prefix='" + xprefix + "' and IndentStk.srl='" + xsrl + "'  order by IndentStk.sno"
        'Added on 23-Dec-2011 By Ritesh
        msqlstr = msqlstr + " where  Indentstk.branch='" + gBranch + "' and IndentStk.yearcode='" + xYearCode + "' and IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "'  " + IIf(gSubtype = "GT", " And IndentStk.Qty>0 ", "") + " order by IndentStk.sno"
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
        rsData.Open "select * from IndentStk where  Indentstk.branch='" + gBranch + "' and yearcode='" + xYearCode + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' And Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    'Added on 23-Dec-2011 By Ritesh
    ElseIf gSubtype = "GT" And InStr(xdesignname, "BARCODE") = 0 Then
        rsData.Open "Select * from IndentStk where  Indentstk.branch='" + gBranch + "' and IndentStk.yearcode='" + xYearCode + "' and  IndentStk.type='" + xtype + "' and IndentStk.prefix='" + xPrefix + "' and IndentStk.srl='" + xsrl + "' And Qty>0 order by IndentStk.sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "Select * from IndentStk where  Indentstk.branch='" + gBranch + "' and IndentStk.yearcode='" + xYearCode + "' and  IndentStk.type='" + xtype + "' and IndentStk.srl='" + xsrl + "' order by IndentStk.sno", CnnDatabase, adOpenStatic, adLockReadOnly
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
            msqlstr = msqlstr + " left outer join [addon@d] on  Addon@D.BRanch+[addon@d].yearcode+[addon@d].type+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("Branch") + rsData.Fields("YearCode") + rsData.Fields("type") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " where   Indentstk.branch='" + gBranch + "' and IndentStk.yearcode='" + rsData.Fields("yearcode") + "' and  IndentStk.type='" + rsData.Fields("type") + "'  and IndentStk.sno='" + rsData.Fields("sno") + "' and IndentStk.srl='" + rsData.Fields("srl") + "' order by IndentStk.sno"
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                mtop = 0
                
                PageBreak xYearCode, xtype, xPrefix, xsrl, xdesignname
                
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from IndentStk"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=IndentStk.code"
                msqlstr = msqlstr + " left outer join [addon@d] on Addon@D.BRanch+[addon@d].yearcode+[addon@d].type+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("Branch") + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
                msqlstr = msqlstr + " where   Indentstk.branch='" + gBranch + "' and IndentStk.yearcode='" + rsData.Fields("yearcode") + "' and  IndentStk.type='" + rsData.Fields("type") + "' and IndentStk.prefix='" + rsData.Fields("prefix") + "' and IndentStk.srl='" + rsData.Fields("srl") + "' and IndentStk.sno='" + rsData.Fields("sno") + "' order by IndentStk.sno"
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
        msqlstr = msqlstr + " left outer join addonmr on addonmr.branch=indentstk.branch and addonmr.yearcode=IndentStk.yearcode and addonmr.type=IndentStk.type and addonmr.srl=IndentStk.srl"
        msqlstr = msqlstr + " left outer join addon@d on addon@D.branch=indentstk.branch and  addon@d.yearcode=IndentStk.yearcode and addon@d.type=IndentStk.type  and addon@d.srl=IndentStk.srl and addon@D.Sno=Indentstk.Sno"
        
        msqlstr = msqlstr + " where  Indentstk.branch='" + gBranch + "' and IndentStk.yearcode='" + xYearCode + "' and IndentStk.type='" + xtype + "'  and IndentStk.srl='" + xsrl + "' order by IndentStk.sno"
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
        msqlstr = msqlstr + " where  Indentstk.branch='" + gBranch + "' and Indentstk.Branch ='" + gBranch + "' And indentstk.yearcode='" + xYearCode + "' and indentstk.type='" + xtype + "' and indentstk.prefix='" + xPrefix + "' and indentstk.srl='" + xsrl + "' order by indentstk.sno"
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
    Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code inner Join Stores on Indentstk.branch=stores.Branch and IndentStk.Store = Stores.Code Inner Join Stores Stores1 on Indentstk.branch=stores1.Branch and IndentStk.IndTo = Stores1.Code order by sno", Grid)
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
    rsStock.Open "select * from " + mTempStock + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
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
        txtsno.text = rsStock!sno
        ComboDataSelect cmbgodown, mFromGodown
        ComboDataSelect cmbgodownto, mToGodown
        
        
        
        Call txtqty.GetData(Abs(rsStock!Qty))
        Call txtqty2.GetData(Abs(rsStock!Qty2))
        'Call txtamt.GetData(rsStock!Amt)
        lblunit.Caption = rsStock!unit
        If Trim(rsStock!Unit2) <> "" Then cmbunit2.text = rsStock!Unit2
        
        txtprodnarr.text = rsStock!Narr
        txtprodwonumber.text = rsStock!IndNumber
        Call allocation.editdata(rsStock)
        
        FrameProduct.Top = (FrmIndent.Height - FrameProduct.Height) / 2
        FrameProduct.Left = (FrmIndent.Width - FrameProduct.Width) / 2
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

Private Sub txtWonumber_DblClick()
    If CmbFromStore.text = "" Then Exit Sub
    If CmbToStore.text = "" Then Exit Sub
     With frmpickdata
            If gCompany = "SURAJ" Then
                .mMultiSelect = True
                
                If gBranch = "HO" Then
                    .mRepStr = "Select Branch+YearCode+Type+a.Prefix+Sno+Srl as Link,Type,Srl,Convert(Varchar(10),Docdate,103) as Docdate,a.Code,Itemmaster.Name,Qty,Qty2,Pending from Indentstk as a" & _
                        " inner join itemmaster on itemmaster.code=a.code" & _
                        " Where Branch='SLCHND' and a.Type in ('SRI','CTI') and a.Docdate>='01-Apr-2024' and Pending >0 and Subtype='IP' " & _
                        " order by a.docdate desc,a.type,a.srl "
                Else
                    .mRepStr = "Select Branch+YearCode+Type+a.Prefix+Sno+Srl as Link,Type,Srl,Convert(Varchar(10),Docdate,103) as Docdate,a.Code,Itemmaster.Name,Qty,Qty2,Pending from Indentstk as a" & _
                        " inner join itemmaster on itemmaster.code=a.code" & _
                        " Where Branch='" + gBranch + "' and a.Type='SRI' and a.Docdate>='01-Apr-2024' and Pending >0 and Subtype='IP' " & _
                        " order by a.docdate desc,a.type,a.srl "
                End If
                
                .mRepCode = "Indent"
                .LblHeading.Caption = "Pick from Indent"
                .Tag = "Indent"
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
                If Len(txtWonumber.text) <= 30 Then
                    OpenRsView rsData, "IndentStk", "YearCode+Type+Prefix+Sno+Srl in (" + txtWonumber.text + ") ", , "(select Name from itemmaster Where Code = indentstk.Code) as Name,* "
                Else
                    OpenRsView rsData, "IndentStk", "Branch+YearCode+Type+Prefix+Sno+Srl in (" + txtWonumber.text + ") ", , "(select Name from itemmaster Where Code = indentstk.Code) as Name,* "
                End If
                If rsData.EOF = False Then
                        rsData.MoveFirst
                    Do While rsData.EOF <> True
                        mSno = GetSnoIncrease(mSno, 5)
                        'mSno = FindValue("Select IsNull(Max(sno),'') from " + mTempStock)
                        'mSno = FindSno(mSno)
                        rsStock.AddNew
                        Call NullValueChange(rsStock)
                        rsStock!Yearcode = gYearcode
                        
                        rsStock!SubType = gSubtype
                        If gSubtype = "IP" Then
                            rsStock!MainType = "PR"
                        Else
                            rsStock!MainType = "IV"
                        End If
                        rsStock!Type = gType
                        rsStock!Prefix = gPrefix
                        rsStock!srl = msrl
                        rsStock!sno = mSno
                        rsStock!Branch = gBranch
                        rsStock!Code = rsData!Code
                        rsStock!Qty = rsData!Qty
                        rsStock!Pending = rsData!Qty
                        
                        mFromStore = FindValue("Select Code From Stores Where Name = '" + CmbFromStore.text + "' and Branch = '" + gBranch + "'")
                        mToStore = FindValue("Select Code From Stores Where Name = '" + CmbToStore.text + "' and Branch = '" + gBranch + "'")
                        
                        rsStock!Store = mFromStore
                        rsStock!IndTo = mToStore
                        rsStock!authids = gUser
                        rsStock!Inddate = DateDoc.mDocDate
                        rsStock!Docdate = DateDoc.mDocDate
                        rsStock!hwserial = gHWSerial
                        rsStock!hwserial2 = gHWSerial2
                        rsStock!IndNumber = rsData!Yearcode + rsData!Type + rsData!Prefix + rsData!sno + rsData!srl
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
                    rsData.MoveNext
                    Loop
                End If
                rsData.Close
                rsStock.Close
            End If
     End With
     Unload frmpickdata
     Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code inner Join Stores on Indentstk.branch=stores.Branch and IndentStk.Store = Stores.Code Inner Join Stores Stores1 on Indentstk.branch=stores1.Branch and IndentStk.IndTo = Stores1.Code order by sno", Grid)
     If Grid.Rows <= 1 Then Grid.Rows = 2
     Grid.FixedRows = 1
     pointerdefault
End Sub
Private Sub Form_Load()
        frmmain.MousePointer = vbHourglass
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
        FrmItemAddon.mtempaddon = mTempItemAddon
        FrmItemAddon.msubtype = gSubtype
        FrmItemAddon.mtype = gType
        FrmAddon.msubtype = gSubtype
        FrmAddon.mtype = gType
        FrmAddon.SetData
       
        
        Call DateDoc.getdate(Date)
        Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code inner Join Stores on Indentstk.branch=stores.Branch and IndentStk.Store = Stores.Code Inner Join Stores Stores1 on Indentstk.branch=stores1.Branch and IndentStk.IndTo = Stores1.Code order by sno", Grid)
        Grid.FixedRows = 1
        'Call comboboxaddfromdata(CmbType, "Select Code+'-'+Name as Type from DocTypes Where Subtype ='IP' And branch = '" + gBranch + "' and left(code,1)<>'%' order by code+'-'+Name", "")
        Call comboboxaddfromdata(CmbFromStore, "Select Name as Store from Stores Where Branch = '" + gBranch + "' Order by Name", "")
        Call comboboxaddfromdata(CmbToStore, "Select Name as Store from Stores Where Branch = '" + gBranch + "' Order by Name", "")
        Call comboboxaddfromdata(cmbgodown, "select name from stores where branch='" + gBranch + "' order by name", "name")
        Call comboboxaddfromdata(cmbgodownto, "select name from stores where branch='" + gBranch + "' " + IIf(mToStore <> "", " And Code in (" + mToStore + ")", "") + "   order by name", "name")
        Call comboboxaddfromdata(cmbissuedby, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
        Call comboboxaddfromdata(cmbissuedto, "select ename+' '+efname+' '+esname as name from employee order by name", "name")
       defvartrtype
        If UCase(Entrymode) <> "ADD" Then GetDataEdit
End Sub

Private Function defvartrtype()
    Dim rstrtype As New ADODB.Recordset
    With rstrtype
        OpenRsView rstrtype, "DocTypes", "Code='" + gType + "' and Branch='" + gBranch + "'"
        If .EOF = False Then
            LblHeading.Caption = !Name
            lblentrymode.Caption = Entrymode + " Mode"
            mDefGodown = FindValue("select name from stores where code='" + !DefaultStore + "' and Branch='" + gBranch + "'")
            mDefGodownto = FindValue("select name from stores where code='" + !DefaultStoreto + "' and Branch='" + gBranch + "'")
            mDefaultStore = !DefaultStore
            mDefaultStoreTo = !DefaultStoreto
            LblHeading.Caption = !Name + " - " + !Code
            If mDefGodown <> "" Then
                cmbgodown.text = mDefGodown
                ComboDataSelect CmbFromStore, mDefGodown
                cmbgodown.Enabled = False
                CmbFromStore.Enabled = False
                If Right(mtype, 2) = "T7" Then cmbgodown.Enabled = True
            End If
            If mDefGodownto <> "" Then
                cmbgodownto.text = mDefGodownto
                ComboDataSelect CmbToStore, mDefGodownto
                cmbgodownto.Enabled = False
                CmbToStore.Enabled = False
                If Right(mtype, 2) = "T7" Then cmbgodownto.Enabled = True
            End If
            mNegStock = IIf(!NegStock = True, "R", "")
            mLockProcess = IIf(!LockProcess = True, True, False)
        End If
        .Close
    End With
End Function

Private Function GetDataEdit()
    Dim rsStock As New ADODB.Recordset
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from IndentStk where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsStock.EOF = False Then
        rsStock.MoveFirst
        Call FrmIndent.DateDoc.getdate(rsStock!Docdate)
        txtsrl.text = msrl
        txtWonumber.text = rsStock!Wonumber
        txtWonumber.Locked = True
        mFromStore = FindValue("Select Code From Stores Where Name = '" + rsStock!Store + "' and Branch = '" + gBranch + "'")
        mToStore = FindValue("Select Code From Stores Where Name = '" + rsStock!IndTo + "' and Branch = '" + gBranch + "'")
                        
        ComboDataSelect CmbFromStore, mFromStore
        ComboDataSelect CmbToStore, mToStore
    End If
    rsStock.Close
    CnnDatabase.Execute "insert into " + mTempStock + " select * from IndentStk where yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * From Addon@D where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "' And Prefix='" + gPrefix + "' And Srl='" + gSrl + "'"
    
    Call griddataentrysetting("IndentRep", " from " + mTempStock + " as Indentstk inner join itemmaster on itemmaster.code=IndentStk.code inner Join Stores on Indentstk.branch=stores.Branch and IndentStk.Store = Stores.Code Inner Join Stores Stores1 on Indentstk.branch=stores1.Branch and IndentStk.IndTo = Stores1.Code order by sno", Grid)
    
    If FindValue("Select isnull(Srl,'') From " + mTempStock + " Where Pending=0") <> "" Then
        gEntrymode = "PRINT"
    Else
        If UCase(gEntrymode) = "DELETE" Then
            cmdGenerate.Caption = "Delete"
            Grid.Enabled = False
        End If
    End If
    
    
    If UCase(gEntrymode) = "PRINT" Then
        cmdGenerate.Enabled = False
        printdoc.getdesigndata gSubtype
        printdoc.Visible = True
    End If
    FrmAddon.GetDataEdit
End Function

Private Sub txtWonumber_GotFocus()
    MousePointer = vbDefault
End Sub
