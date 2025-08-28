VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmNCR 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8400
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13305
   ClipControls    =   0   'False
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
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8400
   ScaleWidth      =   13305
   Begin VB.TextBox txtF032 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   12360
      Locked          =   -1  'True
      MaxLength       =   25
      TabIndex        =   70
      Text            =   "Text1"
      Top             =   5160
      Width           =   735
   End
   Begin VB.TextBox txtf031 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   10800
      Locked          =   -1  'True
      MaxLength       =   25
      TabIndex        =   68
      Text            =   "Text1"
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox txtF030 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   10800
      Locked          =   -1  'True
      MaxLength       =   25
      TabIndex        =   65
      Text            =   "Text1"
      Top             =   4560
      Width           =   2295
   End
   Begin VB.TextBox cmbdept 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9600
      MaxLength       =   100
      TabIndex        =   64
      Text            =   "Text1"
      Top             =   2880
      Width           =   3495
   End
   Begin VB.TextBox txttime 
      Appearance      =   0  'Flat
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      Height          =   375
      Left            =   3240
      MaxLength       =   25
      TabIndex        =   63
      Top             =   6240
      Width           =   1815
   End
   Begin VB.TextBox txtbillNo 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   7560
      Locked          =   -1  'True
      MaxLength       =   25
      TabIndex        =   59
      Text            =   "Text1"
      Top             =   5160
      Width           =   1815
   End
   Begin VB.TextBox txtgrndate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   4920
      Locked          =   -1  'True
      MaxLength       =   25
      TabIndex        =   58
      Text            =   "Text1"
      Top             =   5160
      Width           =   1575
   End
   Begin VB.TextBox txtgrnno 
      Appearance      =   0  'Flat
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   0
      EndProperty
      Height          =   375
      Left            =   1920
      Locked          =   -1  'True
      MaxLength       =   25
      TabIndex        =   57
      Text            =   "Text1"
      Top             =   5160
      Width           =   1815
   End
   Begin VB.TextBox txtParty 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      Locked          =   -1  'True
      MaxLength       =   200
      TabIndex        =   54
      Top             =   4560
      Width           =   6975
   End
   Begin SSLProd.printdoc PrintDoc 
      Height          =   3735
      Left            =   3480
      TabIndex        =   52
      Top             =   720
      Visible         =   0   'False
      Width           =   5175
      _extentx        =   9128
      _extenty        =   6588
   End
   Begin VB.CommandButton cmdNCR 
      Caption         =   "NCR Clearance"
      Height          =   495
      Left            =   5040
      TabIndex        =   51
      Top             =   2400
      Visible         =   0   'False
      Width           =   2415
   End
   Begin VB.TextBox txtF007 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   12120
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   50
      Text            =   "Text1"
      Top             =   720
      Width           =   975
   End
   Begin VB.ComboBox cmbStore 
      Height          =   360
      Left            =   5520
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   49
      Top             =   3600
      Width           =   3735
   End
   Begin VB.TextBox txtF021 
      Appearance      =   0  'Flat
      Height          =   615
      Left            =   360
      MaxLength       =   250
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   47
      Text            =   "FrmNCR.frx":0000
      Top             =   7080
      Width           =   6135
   End
   Begin VB.TextBox txtF017 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3240
      MaxLength       =   200
      TabIndex        =   45
      Text            =   "Text1"
      Top             =   5760
      Width           =   9735
   End
   Begin VB.TextBox txtF018 
      Appearance      =   0  'Flat
      Height          =   615
      Left            =   7440
      MaxLength       =   250
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   43
      Text            =   "FrmNCR.frx":0006
      Top             =   7080
      Width           =   4935
   End
   Begin VB.TextBox txtF016 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   10800
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   41
      Text            =   "Text1"
      Top             =   4080
      Width           =   2295
   End
   Begin VB.TextBox txtF015 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   10800
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   39
      Text            =   "Text1"
      Top             =   3600
      Width           =   2295
   End
   Begin VB.TextBox txtF014 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   37
      Text            =   "Text1"
      Top             =   4080
      Width           =   7335
   End
   Begin VB.TextBox txtF013 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      MaxLength       =   25
      TabIndex        =   35
      Text            =   "Text1"
      Top             =   3600
      Width           =   2415
   End
   Begin VB.TextBox txtF012 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9600
      MaxLength       =   100
      TabIndex        =   32
      Text            =   "Text1"
      Top             =   2400
      Width           =   3495
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      Height          =   255
      Left            =   9600
      TabIndex        =   27
      Top             =   1920
      Width           =   3495
      Begin VB.OptionButton optF011 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Rework"
         Height          =   255
         Index           =   2
         Left            =   2280
         TabIndex        =   30
         Top             =   0
         Width           =   1095
      End
      Begin VB.OptionButton optF011 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Reject"
         Height          =   255
         Index           =   1
         Left            =   1080
         TabIndex        =   29
         Top             =   0
         Width           =   855
      End
      Begin VB.OptionButton optF011 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Hold"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   28
         Top             =   0
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      Height          =   255
      Left            =   9600
      TabIndex        =   22
      Top             =   1440
      Width           =   3495
      Begin VB.OptionButton OptF010 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Minor"
         Height          =   255
         Index           =   2
         Left            =   2280
         TabIndex        =   25
         Top             =   0
         Width           =   855
      End
      Begin VB.OptionButton OptF010 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Medium"
         Height          =   255
         Index           =   1
         Left            =   1080
         TabIndex        =   24
         Top             =   0
         Width           =   1335
      End
      Begin VB.OptionButton OptF010 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Major"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   23
         Top             =   0
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.TextBox txtF009 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3480
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   21
      Text            =   "Text1"
      Top             =   2400
      Width           =   975
   End
   Begin VB.TextBox txtF022 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      MaxLength       =   250
      TabIndex        =   20
      Text            =   "Text1"
      Top             =   1800
      Width           =   5655
   End
   Begin VB.TextBox txtF008 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   19
      Text            =   "Text1"
      Top             =   1320
      Width           =   5655
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   9600
      TabIndex        =   18
      Top             =   720
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   94437377
      CurrentDate     =   40642
   End
   Begin VB.TextBox txtF006 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   4920
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   720
      Width           =   3615
   End
   Begin VB.TextBox txtSrl 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   495
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   14415
      Begin XButtons.XButton cmdexit 
         Height          =   405
         Left            =   12900
         TabIndex        =   6
         Top             =   40
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   714
         ForeColor       =   0
         ImageLeft       =   3
         Picture         =   "FrmNCR.frx":000C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   723520
      End
      Begin VB.Label lblheading 
         BackStyle       =   0  'Transparent
         Caption         =   "NCR Entry"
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
         Height          =   375
         Left            =   240
         TabIndex        =   7
         Top             =   105
         Width           =   7215
      End
   End
   Begin VB.Frame framefooter 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   0
      TabIndex        =   0
      Top             =   7800
      Width           =   13300
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   9960
         TabIndex        =   1
         Top             =   45
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "FrmNCR.frx":0566
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   922422
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12165
         TabIndex        =   2
         Top             =   50
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmNCR.frx":0AC0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   922422
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   11040
         TabIndex        =   3
         Top             =   45
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmNCR.frx":101A
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   922422
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   11040
         TabIndex        =   4
         Top             =   15
         Visible         =   0   'False
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmNCR.frx":1574
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   922422
      End
      Begin VB.Line Line1 
         X1              =   -840
         X2              =   13320
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "Width"
      Height          =   255
      Left            =   11400
      TabIndex        =   69
      Top             =   5160
      Width           =   975
   End
   Begin VB.Label Label27 
      BackStyle       =   0  'Transparent
      Caption         =   "Thickness"
      Height          =   255
      Left            =   9480
      TabIndex        =   67
      Top             =   5160
      Width           =   1335
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Code"
      Height          =   255
      Left            =   9480
      TabIndex        =   66
      Top             =   4560
      Width           =   1335
   End
   Begin VB.Label Label26 
      BackStyle       =   0  'Transparent
      Caption         =   "Time Waste to Correct"
      Height          =   375
      Left            =   360
      TabIndex        =   62
      Top             =   6240
      Width           =   2535
   End
   Begin VB.Label Label25 
      BackStyle       =   0  'Transparent
      Caption         =   "Department"
      Height          =   255
      Left            =   8040
      TabIndex        =   61
      Top             =   2880
      Width           =   1815
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Bill No"
      Height          =   255
      Left            =   6600
      TabIndex        =   60
      Top             =   5160
      Width           =   855
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "GRN Date"
      Height          =   255
      Left            =   3840
      TabIndex        =   56
      Top             =   5160
      Width           =   1335
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "GRN No."
      Height          =   375
      Left            =   360
      TabIndex        =   55
      Top             =   5160
      Width           =   1455
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "Party Name"
      Height          =   375
      Left            =   360
      TabIndex        =   53
      Top             =   4560
      Width           =   1455
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
      Height          =   375
      Left            =   4680
      TabIndex        =   48
      Top             =   3600
      Width           =   1455
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Preventive Action plan by the Department against which NCR Generated"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   46
      Top             =   6720
      Width           =   6255
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "On Line Action Take - By QC"
      Height          =   255
      Left            =   360
      TabIndex        =   44
      Top             =   5760
      Width           =   2775
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Action Taken on Non Conformity Materia By HOD"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7440
      TabIndex        =   42
      Top             =   6720
      Width           =   5655
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Supervisor"
      Height          =   375
      Left            =   9480
      TabIndex        =   40
      Top             =   4080
      Width           =   1455
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Operator"
      Height          =   375
      Left            =   9480
      TabIndex        =   38
      Top             =   3600
      Width           =   1455
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Machine"
      Height          =   375
      Left            =   360
      TabIndex        =   36
      Top             =   4080
      Width           =   1455
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Roll No."
      Height          =   375
      Left            =   360
      TabIndex        =   34
      Top             =   3600
      Width           =   3255
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Detail of Non-Conformity Material"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   33
      Top             =   3120
      Width           =   2775
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Generated By"
      Height          =   255
      Left            =   8040
      TabIndex        =   31
      Top             =   2400
      Width           =   2055
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Online Status"
      Height          =   255
      Left            =   8040
      TabIndex        =   26
      Top             =   1920
      Width           =   1575
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Category"
      Height          =   255
      Left            =   8040
      TabIndex        =   16
      Top             =   1440
      Width           =   2055
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Quantity Of Defective Material"
      Height          =   375
      Left            =   360
      TabIndex        =   15
      Top             =   2400
      Width           =   3255
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Defetct Details"
      Height          =   255
      Left            =   360
      TabIndex        =   14
      Top             =   1800
      Width           =   2055
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Job Name"
      Height          =   255
      Left            =   360
      TabIndex        =   13
      Top             =   1320
      Width           =   2055
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Shift"
      Height          =   375
      Left            =   11400
      TabIndex        =   12
      Top             =   720
      Width           =   735
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
      Height          =   255
      Left            =   9000
      TabIndex        =   11
      Top             =   720
      Width           =   2055
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "W.O. No."
      Height          =   255
      Left            =   3960
      TabIndex        =   10
      Top             =   720
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "NCR No."
      Height          =   255
      Left            =   360
      TabIndex        =   8
      Top             =   720
      Width           =   2055
   End
End
Attribute VB_Name = "FrmNCR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mEntrymode As String, mYearCode As String, mtype As String
    Public mprefix As String, msrl As String, mSno As String, msubtype As String
    
    'Printing
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign1 As New ADODB.Recordset, rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mBatch As String, mFinalStore As String
    Dim mQtyLock As Boolean, mInkType As Boolean
    Dim mAutoTransfer As Boolean
    Public mToStore As String
    
Private Sub cmdexit_Click()
    Unload Me
    Exit Sub
End Sub

Private Sub cmdNCR_Click()
    FrmNCRClear.Show vbModal
    If FrmNCRClear.Tag <> "" Then
        Unload Me
    Else
        Unload FrmNCRClear
    End If
End Sub

Private Sub cmdprint_Click()
    printdoc.getdesigndata "SG"
    printdoc.Top = (Me.Height - printdoc.Height) / 2
    printdoc.Left = (Me.Width - printdoc.Width) / 2
    printdoc.Visible = True
End Sub

Private Sub cmdsave_Click()
    Dim mStore As String, mStr As String
    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbStore.text + "'")
    
    
    If msubtype = "MP" Then
        mStr = "Select IsNull(WONumber,'') From Stock " _
            & " Where Batch='" + txtF013.text + "' And Branch='" + gBranch + "' And Store='" + mStore + "'" _
            & " And YearCode='" + mYearCode + "' And Type='" + mtype + "' And Prefix='" + mprefix + "' And Srl='" + msrl + "' And Sno='" + mSno + "'"
    End If
            
        
    If FindValue(mStr) <> txtF006.Tag Then
        MsgBox "Work Order Not Found", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    txtSrl.text = FindDocno("select isnull(max(srl),'') as srl from AddonSG where yearcode='" + gYearcode + "' and type='NCR' and prefix='" + Space(8) + "'")
    
    CnnDatabase.BeginTrans
    
    Dim rsData As New ADODB.Recordset, i As Integer
    
    CnnDatabase.Execute "Update Stock Set NotInStock=1,QcDone=0 Where YearCode='" + mYearCode + "' And Branch='" + gBranch + "' " _
        & " And Type='" + mtype + "' And Prefix='" + mprefix + "' And Srl='" + msrl + "' And Sno='" + mSno + "'"
    
    OpenRsAdd rsData, "AddonSG", ""
    
    With rsData
        .AddNew
        NullValueChange rsData
        
        
        !YearCode = gYearcode
        !Branch = gBranch
        !Type = mtype
        !Prefix = mprefix
        !srl = txtSrl.text
        !Branch = gBranch
        !F001 = mYearCode + mtype + mprefix + mSno + msrl
        !F006 = txtF006.text
        !F007 = txtF007.text
        !F008 = txtF008.text
        !F009 = txtF009.text
        !F012 = txtF012.text
        !F013 = txtF013.text
        !F014 = txtF014.text
        !F015 = txtF015.text
        !F016 = txtF016.text
        !F017 = txtF017.text
        !F018 = txtF018.text
        '!F019 = txtF019.text
        '!F020 = txtF020.text
        '!F021 = txtF021.text
        !F022 = txtF022.text
        'Change by Ritesh on 12-Apr-2011
        !F023 = txtparty.text
        !F024 = txtgrnno.text
        !F025 = txtgrndate.text
        !F026 = txtbillNo.text
        !F027 = cmbdept.text
        !F028 = txtF021.text
        !F029 = txttime.text
        !F030 = txtF030.text
        !F031 = txtf031.text
        !F032 = txtF032.text
        !Docdate = DTPicker1.Value
        If OptF010(0).Value = True Then i = 0
        If OptF010(1).Value = True Then i = 1
        If OptF010(2).Value = True Then i = 2
        !F010 = OptF010(i).Caption

        If optF011(0).Value = True Then i = 0
        If optF011(1).Value = True Then i = 1
        If optF011(2).Value = True Then i = 2
        !F011 = optF011(i).Caption
        .Update
    End With
    
    CnnDatabase.CommitTrans
    
    TextBoxBlank Me
    txtF006.Tag = ""
    
End Sub

Private Sub Form_Load()
    CenterMe Me
    TextBoxBlank Me
    comboboxaddfromdata cmbStore, "Select Name from Stores where Branch='" + gBranch + "' Order by Name", "Name"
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

Private Sub txtF013_Validate(Cancel As Boolean)
    txtF013.Tag = txtF013.text
    mYearCode = "": mtype = "": mtype = "": msrl = ""
    mEntrymode = "Add"
    Dim mStore As String
    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbStore.text + "'")
    cmdNCR.Visible = False
    
    TextBoxBlank Me
    
    Dim rsStk As New ADODB.Recordset
    rsStk.CursorLocation = adUseClient
    rsStk.Open "Select Top 1 YearCode,Branch,SubType,Type,Prefix,Srl,Sno,Docdate,WoNumber,Shift,Machine,EmpID,Qty,Code,xthickness,xwidth,Party,BillNumber From Stock where Store='" + mStore + "' And Batch='" + txtF013.Tag + "' And Branch='" + gBranch + "' and Notinstock = 0 and Subtype in ('IC','MP')  Order By touchvalue Desc", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsStk.EOF = False Then
        mYearCode = rsStk!YearCode
        mtype = rsStk!Type
        mprefix = rsStk!Prefix
        msrl = rsStk!srl
        mSno = rsStk!Sno
        msubtype = rsStk!SubType
        
        'txtF008.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + rsStk!Code + "'")
        
        If InStr("IC RP", rsStk!SubType) <> 0 Then
            txtgrnno.text = rsStk!Type + " " + rsStk!srl
            txtgrndate.text = rsStk!Docdate
            txtparty.text = FindValue("Select IsNull(Name,'') from Master where Code='" + rsStk!Party + "'")
            txtbillNo.text = rsStk!BillNumber
            txtF030 = rsStk!Code
            txtf031 = rsStk!xThickness
            txtF032 = rsStk!xWidth
        Else
            txtF006.Tag = FindValue("Select IsNull(COde,'') From WorkOrder where Branch='" + gBranch + "' And YearCode+Type+Prefix+Srl='" + rsStk!WoNumber + "'")
            'rsStk!WoNumber
            txtF006.text = FindValue("Select IsNull(wONO,'') From WorkOrder where Branch='" + gBranch + "' And YearCode+Type+Prefix+Srl='" + rsStk!WoNumber + "'")
            txtF008.text = FindValue("Select IsNull(Name,'') From ItemMaster where Code='" + txtF006.Tag + "'")
            txtF030 = rsStk!Code
            txtf031 = rsStk!xThickness
            txtF032 = rsStk!xWidth
        End If
        
        txtF007.text = rsStk!Shift
                
        txtF009.text = rsStk!Qty
        txtF014.text = rsStk!Machine
        txtF015.text = FindValue("Select IsNull(EName+' '+EsName,'') from Employee where EmpID='" + rsStk!EmpID + "'")
        txtF016.text = ""
        
    
    End If
    rsStk.Close
    
    If mYearCode + msrl <> "" Then
        OpenRsView rsStk, "", , "Select * From AddonSG where F001='" + mYearCode + mtype + mprefix + mSno + msrl + "' And Branch='" + gBranch + "'"
        If rsStk.EOF = False Then
            DTPicker1.Value = rsStk!Docdate
            txtF006.text = rsStk!F006
            txtF007.text = rsStk!F007
            txtF008.text = rsStk!F008
            txtF009.text = rsStk!F009
            txtF012.text = rsStk!F012
            txtF013.text = rsStk!F013
            txtF014.text = rsStk!F014
            txtF015.text = rsStk!F015
            txtF016.text = rsStk!F016
            txtF017.text = rsStk!F017
            txtF018.text = rsStk!F018
            'txtF019.text = rsStk!F019
            'txtF020.text = rsStk!F020
            'Change By Ritesh 12-Apr-2011
            txtF021.text = rsStk!F028
            txtF022.text = rsStk!F022
            txtparty.text = rsStk!F023
            txtgrnno.text = rsStk!F024
            txtgrndate.text = rsStk!F025
            txtbillNo.text = rsStk!F026
            cmbdept.text = rsStk!F027
            txtF030.text = rsStk!F030
            txtf031.text = rsStk!F031
            txtF032.text = rsStk!F032
            
            If rsStk!F010 = OptF010(0).Caption Then OptF010(0).Value = True
            If rsStk!F010 = OptF010(1).Caption Then OptF010(1).Value = True
            If rsStk!F010 = OptF010(2).Caption Then OptF010(2).Value = True
            
            If rsStk!F011 = optF011(0).Caption Then optF011(0).Value = True
            If rsStk!F011 = optF011(1).Caption Then optF011(1).Value = True
            If rsStk!F011 = optF011(2).Caption Then optF011(2).Value = True
            
            cmdNCR.Visible = True
        End If
        rsStk.Close
    End If
End Sub

Private Function PrintVoucher(xyearcode As String, xtype As String, xprefix As String, xsrl As String, xdesignname As String)
    Dim msqlstr As String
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
        msqlstr = " from AddonSG" _
            & " Left Outer Join Stock on Stock.YearCode=Left(AddonSG.F001,11) And Stock.Branch=AddonSG.Branch " _
            & "   And Stock.Type=SubString(AddonSG.F012,12,3) And Stock.Prefix=SubString(AddonSG.F012,15,8)" _
            & "   And Stock.Sno=SubString(AddonSG.F012,23,5) And Stock.Srl=SubString(AddonSG.F012,28,7)"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from AddonSG" _
            & " Left Outer Join Stock on Stock.YearCode=Left(AddonSG.F001,11) And Stock.Branch=AddonSG.Branch " _
            & "   And Stock.Type=SubString(AddonSG.F012,12,3) And Stock.Prefix=SubString(AddonSG.F012,15,8)" _
            & "   And Stock.Sno=SubString(AddonSG.F012,23,5) And Stock.Srl=SubString(AddonSG.F012,28,7)"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    
    lastpage = True
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from AddonSG" _
            & " Left Outer Join Stock on Stock.YearCode=Left(AddonSG.F001,11) And Stock.Branch=AddonSG.Branch " _
            & "   And Stock.Type=SubString(AddonSG.F012,12,3) And Stock.Prefix=SubString(AddonSG.F012,15,8)" _
            & "   And Stock.Sno=SubString(AddonSG.F012,23,5) And Stock.Srl=SubString(AddonSG.F012,28,7)"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

