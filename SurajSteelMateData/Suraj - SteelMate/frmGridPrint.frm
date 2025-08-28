VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{143BC727-C2E3-11D3-8405-008048CACFAA}#1.1#0"; "Etched.ocx"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.ocx"
Object = "{88B5849D-DAF2-41EB-A3D0-1BC126D401C6}#1.2#0"; "NatureContainer.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form frmGridPrint 
   Caption         =   "Form6"
   ClientHeight    =   8430
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14235
   LinkTopic       =   "Form6"
   ScaleHeight     =   8430
   ScaleWidth      =   14235
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog comDialog 
      Left            =   2484
      Top             =   12
      _ExtentX        =   688
      _ExtentY        =   688
      _Version        =   393216
   End
   Begin NatureContainer.NatContainer SSPanel1 
      Height          =   4680
      Left            =   3
      Top             =   480
      Width           =   4755
      _ExtentX        =   8387
      _ExtentY        =   8255
      BackColor       =   14409931
      Begin VB.CheckBox chkZero 
         Appearance      =   0  'Flat
         BackColor       =   &H00DBE0CB&
         Caption         =   "Print Space for Zero"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   204
         Left            =   120
         TabIndex        =   19
         Tag             =   "0"
         Top             =   3705
         Width           =   1830
      End
      Begin VB.ComboBox cboPrinter 
         Appearance      =   0  'Flat
         Height          =   315
         ItemData        =   "frmGridPrint.frx":0000
         Left            =   1425
         List            =   "frmGridPrint.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   2355
         Width           =   3210
      End
      Begin VB.ComboBox cmbOutput 
         Appearance      =   0  'Flat
         Height          =   315
         IntegralHeight  =   0   'False
         ItemData        =   "frmGridPrint.frx":0004
         Left            =   1425
         List            =   "frmGridPrint.frx":0023
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   1920
         Width           =   3210
      End
      Begin VB.TextBox txtChar 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4335
         MaxLength       =   1
         TabIndex        =   16
         Text            =   ","
         Top             =   2775
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.TextBox txtOutput 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   375
         Left            =   1425
         TabIndex        =   15
         Top             =   2775
         Width           =   2895
      End
      Begin VB.CheckBox chkGridHor 
         Appearance      =   0  'Flat
         BackColor       =   &H00DBE0CB&
         Caption         =   "Horizontal"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   204
         Left            =   3405
         TabIndex        =   13
         Tag             =   "0"
         Top             =   1215
         Width           =   1275
      End
      Begin VB.CheckBox chkGridVer 
         Appearance      =   0  'Flat
         BackColor       =   &H00DBE0CB&
         Caption         =   "Vertical"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   204
         Left            =   3405
         TabIndex        =   12
         Tag             =   "0"
         Top             =   1530
         Width           =   1275
      End
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         BackColor       =   &H00DBE0CB&
         Caption         =   " Print Quality "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   924
         Left            =   1920
         TabIndex        =   9
         Tag             =   "0"
         Top             =   900
         Width           =   1320
         Begin VB.OptionButton optQuality 
            Appearance      =   0  'Flat
            BackColor       =   &H00DBE0CB&
            Caption         =   "Graphical"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   216
            Index           =   1
            Left            =   120
            TabIndex        =   11
            Tag             =   "0"
            Top             =   636
            Value           =   -1  'True
            Width           =   1164
         End
         Begin VB.OptionButton optQuality 
            Appearance      =   0  'Flat
            BackColor       =   &H00DBE0CB&
            Caption         =   "Draft"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   216
            Index           =   0
            Left            =   120
            TabIndex        =   10
            Tag             =   "0"
            Top             =   276
            Width           =   840
         End
      End
      Begin VB.OptionButton optPrint 
         Appearance      =   0  'Flat
         BackColor       =   &H00DBE0CB&
         Caption         =   "Printer output"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   216
         Index           =   1
         Left            =   108
         TabIndex        =   6
         Tag             =   "0"
         Top             =   408
         Value           =   -1  'True
         Width           =   1500
      End
      Begin VB.OptionButton optPrint 
         Appearance      =   0  'Flat
         BackColor       =   &H00DBE0CB&
         Caption         =   "Report Preview"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   216
         Index           =   0
         Left            =   108
         TabIndex        =   5
         Tag             =   "0"
         Top             =   108
         Width           =   1500
      End
      Begin VB.Frame Frame1 
         Appearance      =   0  'Flat
         BackColor       =   &H00DBE0CB&
         Caption         =   " Page Orientation "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   924
         Left            =   72
         TabIndex        =   2
         Tag             =   "0"
         Top             =   900
         Width           =   1740
         Begin VB.OptionButton optOrient 
            Appearance      =   0  'Flat
            BackColor       =   &H00DBE0CB&
            Caption         =   "Landscape"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   216
            Index           =   1
            Left            =   540
            TabIndex        =   4
            Tag             =   "0"
            Top             =   612
            Width           =   1095
         End
         Begin VB.OptionButton optOrient 
            Appearance      =   0  'Flat
            BackColor       =   &H00DBE0CB&
            Caption         =   "Portrait"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   7.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   216
            Index           =   0
            Left            =   540
            TabIndex        =   3
            Tag             =   "0"
            Top             =   252
            Value           =   -1  'True
            Width           =   840
         End
         Begin VB.Image Image1 
            Height          =   480
            Left            =   60
            Picture         =   "frmGridPrint.frx":00B9
            Top             =   315
            Width           =   480
         End
      End
      Begin VB.ComboBox cmbPaperSize 
         Appearance      =   0  'Flat
         Height          =   315
         IntegralHeight  =   0   'False
         ItemData        =   "frmGridPrint.frx":07FB
         Left            =   1425
         List            =   "frmGridPrint.frx":07FD
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   3210
         Width           =   3210
      End
      Begin XButtons.XButton cmdPages 
         Height          =   465
         Left            =   1110
         TabIndex        =   0
         Top             =   4170
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         ForeColor       =   0
         Caption         =   "Cofigure Page size"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3279774
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   2520
         TabIndex        =   7
         ToolTipText     =   "Go Ahead"
         Top             =   4170
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "frmGridPrint.frx":07FF
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3279774
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   3615
         TabIndex        =   8
         Top             =   4170
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "frmGridPrint.frx":0E39
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3279774
      End
      Begin XButtons.XButton cmdSet 
         Height          =   465
         Left            =   15
         TabIndex        =   14
         ToolTipText     =   "Cancel the Print Session"
         Top             =   4170
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         ForeColor       =   0
         Caption         =   "Printer P&roperties"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3279774
      End
      Begin Etched.EtchedLine EtchedLine1 
         Height          =   30
         Index           =   0
         Left            =   30
         TabIndex        =   20
         Top             =   4140
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   53
      End
      Begin Numbers.NumberC txtCopies 
         Height          =   330
         Left            =   2880
         TabIndex        =   21
         Tag             =   "0"
         Top             =   60
         Width           =   465
         _ExtentX        =   820
         _ExtentY        =   582
         Decimals        =   0
         AllowNegative   =   0   'False
         Enabled         =   0   'False
         Text            =   "1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   0
      End
      Begin Etched.EtchedLine EtchedLine1 
         Height          =   30
         Index           =   1
         Left            =   15
         TabIndex        =   22
         Top             =   810
         Width           =   5100
         _ExtentX        =   8996
         _ExtentY        =   53
      End
      Begin Numbers.NumberC txtZoom 
         Height          =   300
         Left            =   2880
         TabIndex        =   23
         ToolTipText     =   "may not be available on all printers"
         Top             =   405
         Width           =   465
         _ExtentX        =   820
         _ExtentY        =   529
         Decimals        =   0
         HighValue       =   "500"
         AllowNegative   =   0   'False
         AllowZero       =   0   'False
         MaxLength       =   3
         Text            =   "0"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   0
         BackColor       =   15925245
      End
      Begin Numbers.NumberC txtWidth 
         Height          =   285
         Left            =   4185
         TabIndex        =   24
         ToolTipText     =   "may not be available on all printers"
         Top             =   3555
         Width           =   450
         _ExtentX        =   794
         _ExtentY        =   503
         HighValue       =   "500"
         AllowNegative   =   0   'False
         AllowZero       =   0   'False
         MaxLength       =   5
         Text            =   "10"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   0
         BackColor       =   15925245
      End
      Begin Numbers.NumberC txtHeight 
         Height          =   285
         Left            =   4185
         TabIndex        =   25
         ToolTipText     =   "may not be available on all printers"
         Top             =   3840
         Width           =   450
         _ExtentX        =   794
         _ExtentY        =   503
         HighValue       =   "500"
         AllowNegative   =   0   'False
         AllowZero       =   0   'False
         MaxLength       =   5
         Text            =   "12"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   0
         BackColor       =   15925245
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Select the Printer"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   3
         Left            =   75
         TabIndex        =   34
         Tag             =   "0"
         Top             =   2430
         Width           =   1230
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Output Device"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   1
         Left            =   75
         TabIndex        =   33
         Tag             =   "0"
         Top             =   1980
         Width           =   1020
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Output File Name"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   2
         Left            =   75
         TabIndex        =   32
         Tag             =   "0"
         Top             =   2865
         Width           =   1215
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Paper width (inches)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   2595
         TabIndex        =   31
         Tag             =   "0"
         Top             =   3600
         Width           =   1410
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Paper height (inches)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   4
         Left            =   2580
         TabIndex        =   30
         Tag             =   "0"
         Top             =   3885
         Width           =   1470
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grid lines:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   3
         Left            =   3405
         TabIndex        =   29
         Tag             =   "0"
         Top             =   960
         Width           =   705
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Zoom% :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   2
         Left            =   1710
         TabIndex        =   28
         Tag             =   "0"
         Top             =   465
         Width           =   630
      End
      Begin VB.Line Line1 
         X1              =   1620
         X2              =   1620
         Y1              =   0
         Y2              =   810
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "No. of Copies:"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1710
         TabIndex        =   27
         Tag             =   "0"
         Top             =   105
         Width           =   990
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Paper Size: (Inch):"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   0
         Left            =   75
         TabIndex        =   26
         Tag             =   "0"
         Top             =   3255
         Width           =   1335
      End
   End
   Begin ComctlLib.ImageList ImageList 
      Left            =   1596
      Top             =   0
      _ExtentX        =   794
      _ExtentY        =   794
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   2
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmGridPrint.frx":15F7
            Key             =   "Portrait"
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "frmGridPrint.frx":1911
            Key             =   "LandScape"
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Report Print"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   276
      Index           =   0
      Left            =   0
      TabIndex        =   36
      Tag             =   "0"
      Top             =   96
      Width           =   1272
   End
   Begin VB.Label lblCaption 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Report Print"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   276
      Left            =   0
      TabIndex        =   35
      Tag             =   "0"
      Top             =   84
      Width           =   1272
   End
End
Attribute VB_Name = "frmGridPrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mOutput As String, mEMail As String
    Dim mfIndex As Integer, mIndex As Integer
    Dim prn As Printer
    Private Declare Function WriteProfileString Lib "kernel32" Alias "WriteProfileStringA" (ByVal lpszSection As String, ByVal lpszKeyName As String, ByVal lpszString As String) As Long

Private Sub Form_Load()
    Dim mPrn As String, mInt As Integer
    XStd.SetColours Me
    On Error Resume Next
    txtOutput.Text = Trim(XStd.ReadLineFromFile("NatureSetup.Inf", "14"))  ' filename
    cmbOutput.ListIndex = 0
    mPrn = Trim(XStd.ReadLineFromFile("NatureSetup.Inf", "04"))  ' PrintQuality
    optQuality(0).Value = IIf(mPrn = "D", True, False)
    mPrn = Trim(XStd.ReadLineFromFile("NatureSetup.Inf", "03"))  ' Paper style
    optOrient(0).Value = IIf(mPrn = "P", True, False)
    optOrient(1).Value = Not optOrient(0).Value
    Image1.Picture = ImageList.ListImages(IIf(mPrn = "P", 0, 1) + 1).Picture
    mPrn = Trim(XStd.ReadLineFromFile("NatureSetup.Inf", "02"))
    mInt = Val(XStd.ReadLineFromFile("NatureSetup.Inf", "08"))  ' ZoomFactor
    txtZoom.Text = IIf(mInt <= 10, 0, mInt)
    chkGridHor = Val(XStd.ReadLineFromFile("NatureSetup.Inf", "09"))  ' Grid Hor.
    chkGridVer = Val(XStd.ReadLineFromFile("NatureSetup.Inf", "10"))  ' Grid Vert.
    txtWidth.Text = Val(XStd.ReadLineFromFile("NatureSetup.Inf", "11")) ' Printer width
    txtHeight.Text = Val(XStd.ReadLineFromFile("NatureSetup.Inf", "12")) ' printer height
    cmbOutput.ListIndex = Val(XStd.ReadLineFromFile("NatureSetup.Inf", "13")) ' Suppress Zero
    chkZero.Value = Val(XStd.ReadLineFromFile("NatureSetup.Inf", "15")) ' Suppress Zero
    mIndex = Val(XStd.ReadLineFromFile("NatureSetup.Inf", "16")) ' Papersize
    ' Add printers available on system.
    With cboPrinter
        For Each prn In Printers
            .AddItem prn.DeviceName
            If prn.DeviceName = mPrn Then .ListIndex = .NewIndex
        Next
        If .ListCount <> 0 And .ListIndex = -1 Then .ListIndex = 0
    End With
End Sub

Private Sub cboPrinter_Change()
    Dim n As Integer, prn As Printer
    On Error Resume Next
    For Each prn In Printers
        If prn.DeviceName = cboPrinter.Text Then
            Set Printer = prn
            Exit For
        End If
    Next
    mfIndex = -1
    cmbPaperSize.Clear
    Call SetDefaultPrinter(Printer.DeviceName, Printer.DriverName, Printer.Port)
    Call CollectPageSizes
End Sub

Private Sub SetDefaultPrinter(ByVal PrinterName As String, ByVal DriverName As String, ByVal PrinterPort As String)
      Dim DeviceLine As String
      Dim R As Integer
      Dim L As Long
      DeviceLine = PrinterName & "," & DriverName & "," & PrinterPort
      ' Store the new printer information in the [WINDOWS] section of
      ' the WIN.INI file for the DEVICE= item
      R = WriteProfileString("windows", "Device", DeviceLine)
      ' Cause all applications to reload the INI file:
      ''l = SendMessage(HWND_BROADCAST, WM_WININICHANGE, 0, ByVal "windows")
End Sub

Private Sub CollectPageSizes()
    Dim mName As String, mstr As String, mArr() As String, n As Integer, m As Integer
    Dim Mrs As New ADODB.Recordset
    mName = Printer.DeviceName
    Mrs.CursorLocation = adUseClient
1
    Mrs.Open "Select Info from PrintInfo where Name='" + mName + "'", Xmain.gsnTfat, adOpenStatic, adLockReadOnly, adCmdText
    If Mrs.EOF = False Then
        mstr = Mrs!Info 'xStd.FieldOfTable("PrintInfo", "Info", "Name='" + mName + "'", , "N")
    End If
    Mrs.Close
    If Trim(mstr) = "" Then
        MsgBox "Printer Page(s) not configured.." + vbCrLf + "Can't Continue", vbCritical + vbOKOnly
        Exit Sub
    End If
    Dim i As Long
    Set Mrs = Nothing
    mArr = Split(mstr, "~")
    cmbPaperSize.Clear
    cmbPaperSize.AddItem "User-Defined"
    cmbPaperSize.ItemData(cmbPaperSize.NewIndex) = 999
    If Trim(mIndex) = 999 Then i = 0
    '
    For n = 0 To UBound(mArr)
        If mArr(n) <> "" Then
            m = InStr(mArr(n), "^")
            cmbPaperSize.AddItem Left(mArr(n), m - 1)
            cmbPaperSize.ItemData(cmbPaperSize.NewIndex) = Mid(mArr(n), m + 1)
            If Trim(Mid(mArr(n), m + 1)) = Trim(mIndex) Then i = n + 1  ' 1st element is user-defined
        End If
    Next
    '
    '   On Error Resume Next
    If cmbPaperSize.ListCount > 0 Then
        cmbPaperSize.ListIndex = i
        cmbPaperSize.TopIndex = i
    End If
End Sub

Private Sub SavePageInfo()
    Dim n As Integer, Mrs As New ADODB.Recordset, mstr As String
    Dim mStr2 As String
    ' collect
'    xStd.WaitProcess True, "Collecting Printer Information.."
    XStd.IamReady "Collecting Printer Information.."
    On Error Resume Next
    mstr = ""
    For n = 1 To 512    '(256 * 2)
        Err.Clear
        Printer.PaperSize = n
        If Err.Number = 0 Then
            mStr2 = "(" & Round(Printer.Width / 1440, 2) & " x " & Round(Printer.Height / 1440, 2) & ")"
            mstr = mstr & mStr2 & " Width : " & Round(Printer.Width / 1440, 2) & " Height : " & Round(Printer.Height / 1440, 2) & "^" & n & "~"
'            mStr = mStr + "Width : " & Round(Printer.Width / 1440, 2) & " Height : " & Round(Printer.Height / 1440, 2) & "^" & n & "~"
        End If
    Next
    On Error GoTo 0
    ' save
    Xmain.gsnTfat.Execute "Delete from PrintInfo where Name='" + Printer.DeviceName + "'"
    Mrs.CursorLocation = adUseClient
    Mrs.Open "Select * from PrintInfo where 1=2", Xmain.gsnTfat, adOpenKeyset, adLockOptimistic, adCmdText
    Mrs.AddNew
    XStd.ReplFields Mrs, Xmain.gsCurBranch
    Mrs!Name = Printer.DeviceName
    Mrs!Info = Trim(mstr)
    Mrs.Update
    Mrs.Close
    Set Mrs = Nothing
    XStd.IamReady
'    xStd.WaitProcess False
End Sub

Private Sub cboPrinter_Click()
    cboPrinter_Change
End Sub

Private Sub cmbOutput_Click()
    If cmbOutput.ListIndex < 0 Then Exit Sub
    txtOutput.Enabled = True
    txtOutput.Width = 3225
    Select Case cmbOutput.ListIndex
    Case 0  ' printer
        txtOutput.Enabled = False
        mOutput = "G"
    Case 1  ' text file output
        Label3(2).Caption = "Text file Name:"
        mOutput = "F"
    Case 2  ' text file & print
        Label3(2).Caption = "Text file Name:"
        mOutput = "FP"
    Case 3  ' text file & view
        Label3(2).Caption = "Text file Name:"
        mOutput = "FV"
    Case 4  ' delimited text file
        Label3(2).Caption = "Text file Name:"
        mOutput = "FD"
        txtChar.Visible = True
        txtOutput.Width = 2850
    Case 5  ' HTML format
        Label3(2).Caption = "HTML file Name:"
        mOutput = "H"
    Case 6  ' EXCEL Format
        Label3(2).Caption = "EXCEL sheet Name:"
        mOutput = "X"
    Case 7  ' Generate EMAIL
        Label3(2).Caption = "EMAIL Address:"
        txtOutput.Text = mEMail
        mOutput = "M"
    Case 8  ' text file & view
        Label3(2).Caption = "Text file Name:"
        mOutput = "R"
    End Select
End Sub

Private Sub cmdPreview_Click()
    Me.Hide
End Sub

Private Sub cmdCancel_Click()
    Me.Tag = "C"
    Me.Hide
End Sub

Private Sub cmdPages_Click()
    SavePageInfo
End Sub

Private Sub cmdSet_Click()
    comDialog.ShowPrinter
End Sub

Private Sub optOrient_Click(Index As Integer)
    Image1.Picture = ImageList.ListImages(Index + 1).Picture
End Sub

Private Sub optPrint_Click(Index As Integer)
    If Index = 1 Then
        Label2.Enabled = True
        txtCopies.Enabled = True
    Else
        Label2.Enabled = False
        txtCopies.Enabled = False
    End If
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
    If Button = vbLeftButton Then XStd.MoveTheForm Me.hWnd
End Sub

Private Sub cmdHelp_Click()
    Me.WhatsThisMode
End Sub

Private Sub cmdSave_Click()
    If cmbOutput.ListIndex < 0 Then cmbOutput.SetFocus: Exit Sub
    If cmbPaperSize.ListIndex = -1 Or cmbPaperSize.ListCount < 1 Then
        XStd.nMsgBox "Printer Page Collection not set in File Menu ..", vbCritical + vbOKOnly
        Exit Sub
    End If
    If Val(txtZoom.Text) <= 10 Then txtZoom.Text = 0
    If optPrint(1) And Val(txtCopies.Text) <= 0 Then
        XStd.nMsgBox "I Require No.of Copies.."
        txtCopies.SetFocus
        Exit Sub
    End If
    Select Case cmbOutput.ListIndex
    Case 0  ' printer
        mOutput = "G"
    Case 1  ' Text file output
        mOutput = "F"
    Case 2  ' Text file & print
        mOutput = "FP"
    Case 3  ' Text file & view
        mOutput = "FV"
    Case 4  ' Delimited text file
        mOutput = "FD"
    Case 5  ' HTML format
        mOutput = "H"
    Case 6  ' EXCEL Format
        mOutput = "X"
    Case 7  ' Generate EMAIL
        mOutput = "M"
    Case 8  ' Generate EMAIL
        mOutput = "R"
    End Select
    ' commented by SDS ' as if filename left blank then its replaced with appropriate REPXXXXX file name
''''    If txtOutput.Enabled And txtOutput.Text = "" Then
''''        XStd.nMsgBox "Output detail not provided..", vbCritical + vbOKOnly
''''        txtOutput.SetFocus
''''        Exit Sub
''''    End If
    '
    With cboPrinter
        If .Text <> "" Then
            For Each prn In Printers
                If .Text = prn.DeviceName Then
                    'Set Xmain.StdPrinter = prn
                    ' save the default printer for the current node
                    XStd.WriteLineToFile "NatureSetup.Inf", "02", prn.DeviceName
                    XStd.WriteLineToFile "NatureSetup.Inf", "03", IIf(optOrient(0).Value, "P", "L")
                    XStd.WriteLineToFile "NatureSetup.Inf", "04", IIf(optQuality(0).Value, "D", "G")
                    XStd.WriteLineToFile "NatureSetup.Inf", "08", txtZoom.Text
                    XStd.WriteLineToFile "NatureSetup.Inf", "09", IIf(chkGridHor.Value = 1, "1", "0")
                    XStd.WriteLineToFile "NatureSetup.Inf", "10", IIf(chkGridVer.Value = 1, "1", "0")
                    XStd.WriteLineToFile "NatureSetup.Inf", "11", txtWidth.Text
                    XStd.WriteLineToFile "NatureSetup.Inf", "12", txtHeight.Text
                    XStd.WriteLineToFile "NatureSetup.Inf", "13", cmbOutput.ListIndex
                    XStd.WriteLineToFile "NatureSetup.Inf", "14", txtOutput.Text
                    XStd.WriteLineToFile "NatureSetup.Inf", "15", IIf(chkZero.Value = 1, "1", "0")
                    XStd.WriteLineToFile "NatureSetup.Inf", "16", Str(cmbPaperSize.ItemData(cmbPaperSize.ListIndex))
                    XStd.WriteLineToFile "NatureSetup.Inf", "17", txtCopies.Text
                    Exit For
                End If
            Next
        End If
    End With
    Me.Tag = "S"
    Me.Hide
End Sub


