VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmDashBoardV3 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Dashboard"
   ClientHeight    =   11055
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   15120
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   11055
   ScaleWidth      =   15120
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command8 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "Pending &OA For WO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   11160
      Width           =   1335
   End
   Begin VB.CommandButton CMDRMPEnding 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "Pending &WO For RM"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   10560
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   1335
      Left            =   6240
      TabIndex        =   25
      Top             =   2760
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   2355
      _Version        =   393216
      RowHeightMin    =   450
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      GridLinesUnpopulated=   1
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton Command7 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "Monthly Sales Export"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   10000
      Width           =   1335
   End
   Begin VB.CommandButton CmdMonthlyOABookExp 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      Caption         =   "Monthly Booking OA Export"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   9400
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridPO 
      Height          =   1695
      Left            =   1800
      TabIndex        =   8
      Top             =   4440
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   2990
      _Version        =   393216
      RowHeightMin    =   450
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton CmdHR 
      Appearance      =   0  'Flat
      BackColor       =   &H00008080&
      Caption         =   "HR Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   8800
      Width           =   1335
   End
   Begin VB.CommandButton CmdFlanges 
      Appearance      =   0  'Flat
      BackColor       =   &H008080FF&
      Caption         =   "Stock Fittings"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   8200
      Width           =   1335
   End
   Begin VB.CommandButton CmdRIndent 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0FF&
      Caption         =   "Indent Roundbar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   7600
      Width           =   1335
   End
   Begin VB.CommandButton CmdIndent 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0FF&
      Caption         =   "Indent SSPS"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   7000
      Width           =   1335
   End
   Begin VB.CommandButton CmdDuty 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
      Caption         =   "Duty Drawback Monthly"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   6400
      Width           =   1335
   End
   Begin VB.CommandButton CmdMeis 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
      Caption         =   "MEIS Ledger Monthly"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   5800
      Width           =   1335
   End
   Begin VB.CommandButton Command5 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "GRN Transist"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   4650
      Width           =   1335
   End
   Begin VB.CommandButton CmdGRN 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "GRN Pending RM"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   4100
      Width           =   1335
   End
   Begin VB.CommandButton CmdPurchase 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      Caption         =   "Purchase"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   5200
      Width           =   1335
   End
   Begin VB.CommandButton Command4 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Caption         =   "PO Pending RM"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3550
      Width           =   1335
   End
   Begin VB.CommandButton Command3 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Caption         =   "PO Booking RM"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2950
      Width           =   1335
   End
   Begin VB.CommandButton CmdMonsales 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "Monthly Sales"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2350
      Width           =   1335
   End
   Begin VB.CommandButton CmdMonthlyOABook 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      Caption         =   "Monthly Booking OA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1190
      Width           =   1335
   End
   Begin VB.CommandButton CmdSales 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "Sales"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1770
      Width           =   1335
   End
   Begin VB.CommandButton CmdOAPending 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      Caption         =   "Order Pending"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   600
      Width           =   1335
   End
   Begin VB.CommandButton CmdOABook 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      Caption         =   "Order Booking"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   50
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridOAProd 
      Height          =   1695
      Left            =   6240
      TabIndex        =   9
      Top             =   4440
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   2990
      _Version        =   393216
      RowHeightMin    =   450
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdExcel 
      Height          =   465
      Left            =   240
      TabIndex        =   15
      Top             =   6360
      Visible         =   0   'False
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   820
      ForeColor       =   0
      TextJustify     =   0
      ImageLeft       =   12.533
      Picture         =   "FrmDashBoardV3.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   4524490
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridHR 
      Height          =   1695
      Left            =   6240
      TabIndex        =   22
      Top             =   720
      Visible         =   0   'False
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   2990
      _Version        =   393216
      RowHeightMin    =   450
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      ScrollTrack     =   -1  'True
      GridLinesUnpopulated=   1
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridDom 
      Height          =   1335
      Left            =   10320
      TabIndex        =   10
      Top             =   720
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   2355
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   450
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridOA 
      Height          =   1335
      Left            =   1800
      TabIndex        =   7
      Top             =   2760
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   2355
      _Version        =   393216
      RowHeightMin    =   450
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridFittings 
      Height          =   1695
      Left            =   1800
      TabIndex        =   26
      Top             =   720
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   2990
      _Version        =   393216
      RowHeightMin    =   450
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      GridLinesUnpopulated=   1
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Gridsales 
      Height          =   1335
      Left            =   10320
      TabIndex        =   27
      Top             =   2760
      Width           =   4695
      _ExtentX        =   8281
      _ExtentY        =   2355
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   450
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label lblExp 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0C0&
      Caption         =   "YOUR TRIAL PERIOD IS EXPIRE ON  :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      TabIndex        =   6
      Top             =   0
      Visible         =   0   'False
      Width           =   5895
   End
End
Attribute VB_Name = "FrmDashBoardV3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mHeight As String, mHeight1 As String

Private Sub CmdDuty_Click()
    GridFittings.Visible = False:     GridHR.Visible = False:    frmmain.StatusBar1.Panels(1).text = "Duty Drawback Ledger Summary"
    GridOA.Visible = False: GridOA.Visible = False: GridPO.Visible = False
    Grid.Visible = False: GridDom.Visible = False: GridOAProd.Visible = False
    Gridsales.Visible = False
    Dim mYearCode As String, mYearCodeold As String
    mYearCode = GetYearCode(Now)
    mYearCodeold = GetYearCodeOld(Now)
    Dim mRs As New ADODB.Recordset
    GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    Grid.Visible = False
    Grid.Cols = 6
    Dim mYear As String, mYearNew As String
    mYear = Right(mYearCode, 4)
    mYearNew = Val(mYear) + 1
    'Grid.Rows = 4
    'Grid.FixedRows = 3
    Grid.Col = 0
    Grid.Row = 0
    Grid.CellFontBold = True
    Grid.CellFontSize = 11
    Grid.CellForeColor = vbBlack
    Grid.CellFontName = "Tahoma"
    Grid.CellFontUnderline = True
    Grid.ColWidth(0) = 1600
    Grid.RowHeight(0) = 450
    Dim i As Integer
    For i = 1 To 3
        Grid.Col = i
        Grid.Row = 1
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
    Next
    
    If FindValue("Select isnull(name,'') from sysobjects where name = 'TmpMonthlyTable'") <> "" Then
        CnnDatabase.Execute "Drop table TmpMonthlyTable"
    End If
    mStr = " Select * into TmpMonthlyTable From (Select 'April' as mnt," _
           & " isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
           & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
           & "  Code =ledger.Code and YearCode <='" + mYearCodeold + "'),0) as op, " _
           & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) =4" _
           & "  Group By Ledger.Branch,Ledger.Code " _
           & "   Union All  Select 'May', " _
           & "   isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
           & "   isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
           & "   Code =ledger.Code and DocDate<='30-Apr-" + mYear + "'),0) as op, " _
           & "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 5 " _
           & "   Group By Ledger.Branch,Ledger.Code Union All " _
           & "   Select 'June', " _
           & "   isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
           & "   isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
           & "   Code =ledger.Code and DocDate<='31-May-" + mYear + "'),0) as op," _
           & "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 6" _
           & "   Group By Ledger.Branch,Ledger.Code Union All" _
           & "   Select 'July'," _
           & "   isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
           & "   isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
           & "   Code =ledger.Code and DocDate<='30-Jun-" + mYear + "'),0) as op," _
           & "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 7" _
           & "   Group By Ledger.Branch,Ledger.Code Union All" _
           & "   Select 'August',isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+"
            
            
           mStr = mStr + " isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
           & " Code =ledger.Code and DocDate<='31-Jul-" + mYear + "'),0) as op, " _
           & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 8 " _
           & "  Group By Ledger.Branch,Ledger.Code  Union All   Select 'September', " _
           & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
           & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
           & "  Code =ledger.Code and DocDate<='31-Aug-" + mYear + "'),0) as op, " _
           & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 9 " _
           & "  Group By Ledger.Branch,Ledger.Code " _
           & "  Union All " _
           & "  Select 'October', " _
           & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
           & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
           & "   Code =ledger.Code and DocDate<='30-sep-" + mYear + "'),0) as op, " _
           & "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 10" _
           & "   Group By Ledger.Branch,Ledger.Code " _
           & "  Union All"
            
           mStr = mStr + " Select 'November'," _
            & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
            & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
            & "  Code =ledger.Code and DocDate<='31-Oct-" + mYear + "'),0) as op, " _
            & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 11 " _
            & "  Group By Ledger.Branch,Ledger.Code " _
            & "  Union All " _
            & "  Select 'December', " _
            & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
            & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
            & "  Code =ledger.Code and DocDate<='30-Nov-" + mYear + "'),0) as op," _
            & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 12" _
            & "  Group By Ledger.Branch,Ledger.Code" _
            & "  Union All" _
            & "  Select 'January'," _
            & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
            & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
            & "  Code =ledger.Code and DocDate<='31-Dec-" + mYear + "'),0) as op," _
            & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 1" _
            & "  Group By Ledger.Branch,Ledger.Code" _
            & "  Union All" _
            & "  Select 'February', " _
            & " isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
            & "     isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
            & "    Code =ledger.Code and DocDate<='31-Jan-" + mYearNew + "'),0) as op, "
                
             mStr = mStr + "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 2" _
                & " Group By Ledger.Branch,Ledger.Code Union All" _
                & " Select 'March',isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
                & " isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
                & " Code =ledger.Code and DocDate<='28-Feb-" + mYearNew + "'),0) as op," _
                & " SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079112257' and MONTH(docdate) = 3" _
                & " Group By Ledger.Branch,Ledger.Code) as a"

    CnnDatabase.Execute mStr
    
    mStr = "Select mnt as Month,Round(Op,2) as Opening,Round(Dr,2) as Debit,Round(Cr,2) as Credit,Round(Op,2)+Round(Dr,2)-Round(CR,2) as Closing from TmpMonthlyTable "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Set Grid.DataSource = mRs
    End If
    mRs.Close
    
    Grid.Rows = Grid.Rows + 1
    mStr = "Select sum(Round(Dr,2)) as Debit,sum(Round(Cr,2)) as Credit from TmpMonthlyTable "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Grid.TextMatrix(Grid.Rows - 1, 1) = "TOTAL"
        Grid.TextMatrix(Grid.Rows - 1, 3) = IIf(IsNull(mRs!Debit) = True, 0, mRs!Debit)
        Grid.TextMatrix(Grid.Rows - 1, 4) = IIf(IsNull(mRs!Credit) = True, 0, mRs!Credit)
        Grid.Col = 1
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
        Grid.Col = 2
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
        Grid.Col = 3
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
        Grid.Col = 4
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
        Grid.Col = 5
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
    End If
    mRs.Close
    
    
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 2000
    Grid.ColWidth(2) = 2000
    Grid.ColWidth(3) = 2000
    Grid.ColWidth(4) = 2000
    Grid.ColWidth(5) = 2000
    Grid.Width = 5 * 2200
    
    For i = 0 To Grid.Cols - 1
        Grid.Col = i
        Grid.Row = 0
        Grid.CellBackColor = vbGreen
        Grid.Font.Bold = True
    Next
    Grid.Height = Grid.Rows * 550
    Grid.Left = CmdOABook.Width + 500
    Grid.Visible = True
    Grid.Top = 0
End Sub

Private Sub CmdExcel_Click()
GridHR.Visible = False
Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mCol As Integer
    Dim mWidth As Double, mPct As Double
    Set Excel = New Excel.Application
    Set WorkBook = Excel.Workbooks.Add
    Set wSheet = WorkBook.Worksheets(1)
    With wSheet.Rows
        'Report Heading
        mRow = 1
        .Font.Name = Gridsales.Font.Name
        .Font.Size = Gridsales.Font.Size
        Dim n As Integer, i As Integer
        For i = 0 To Gridsales.Rows - 1
            mCol = 0
            For n = Gridsales.FixedCols To Gridsales.Cols - 1
                .Cells(mRow, n) = Gridsales.TextMatrix(i, n)
                Gridsales.Col = n
                Gridsales.Row = i
                wSheet.Cells(mRow, n).Borders.LineStyle = xlContinuous
                If Gridsales.CellFontBold = True Then
                    wSheet.Cells(mRow, n).Font.Bold = True
                End If
                If Gridsales.CellBackColor = vbGreen Then
                    wSheet.Range("A" & mRow & ":D" & mRow & "").Font.Bold = True
                End If
            Next
            mRow = mRow + 1
        Next
        wSheet.Range("A1:F1").RowHeight = 20
        wSheet.Range("A2:F100").RowHeight = 18
        wSheet.Range("A1:A100").ColumnWidth = 8.6
        wSheet.Range("B1:B100").ColumnWidth = 30
        wSheet.Range("C1:C100").ColumnWidth = 8.5
        wSheet.Range("D1:D100").ColumnWidth = 9.5
        wSheet.Range("E1:E100").ColumnWidth = 8
        wSheet.Range("F1:F100").ColumnWidth = 40
        'wSheet.Range("A1:F1").Font.Bold = False
        wSheet.Range("A1:F200").WrapText = True
        wSheet.Range("A1:F1").HorizontalAlignment = xlCenter
        wSheet.Range("A1:F200").VerticalAlignment = xlCenter
    End With
    
    
    Set wSheet = WorkBook.Worksheets(2)
    With wSheet.Rows
        'Report Heading
        mRow = 1
        .Font.Name = GridOA.Font.Name
        .Font.Size = GridOA.Font.Size
        'Dim n As Integer, i As Integer
        For i = 0 To GridOA.Rows - 1
            mCol = 0
            For n = GridOA.FixedCols To GridOA.Cols - 2
                .Cells(mRow, n) = GridOA.TextMatrix(i, n)
                GridOA.Col = n
                GridOA.Row = i
                wSheet.Cells(mRow, n).Borders.LineStyle = xlContinuous
                If GridOA.CellFontBold = True Then
                    wSheet.Cells(mRow, n).Font.Bold = True
                End If
                If GridOA.CellBackColor = vbGreen Then
                    wSheet.Range("A" & mRow & ":D" & mRow & "").Font.Bold = True
                End If
            Next
            mRow = mRow + 1
        Next
        wSheet.Range("A1:F1").RowHeight = 20
        wSheet.Range("A2:F100").RowHeight = 18
        wSheet.Range("A1:A100").ColumnWidth = 8.6
        wSheet.Range("B1:B100").ColumnWidth = 30
        wSheet.Range("C1:C100").ColumnWidth = 8.5
        wSheet.Range("D1:D100").ColumnWidth = 9.5
        wSheet.Range("E1:E100").ColumnWidth = 8
        wSheet.Range("F1:F100").ColumnWidth = 40
        'wSheet.Range("A1:F1").Font.Bold = False
        wSheet.Range("A1:F200").WrapText = True
        wSheet.Range("A1:F1").HorizontalAlignment = xlCenter
        wSheet.Range("A1:F200").VerticalAlignment = xlCenter
    End With
    
    
    Set wSheet = WorkBook.Worksheets(3)
    With wSheet.Rows
        'Report Heading
        mRow = 1
        .Font.Name = GridDom.Font.Name
        .Font.Size = GridDom.Font.Size
        'Dim n As Integer, i As Integer
        For i = 0 To GridDom.Rows - 1
            mCol = 0
            For n = GridDom.FixedCols To GridDom.Cols - 2
                .Cells(mRow, n) = GridDom.TextMatrix(i, n)
                GridDom.Col = n
                GridDom.Row = i
                wSheet.Cells(mRow, n).Borders.LineStyle = xlContinuous
                If GridDom.CellFontBold = True Then
                    wSheet.Cells(mRow, n).Font.Bold = True
                End If
                If GridDom.CellBackColor = vbGreen Then
                    wSheet.Range("A" & mRow & ":D" & mRow & "").Font.Bold = True
                End If
            Next
            mRow = mRow + 1
        Next
        wSheet.Range("A1:F1").RowHeight = 20
        wSheet.Range("A2:F100").RowHeight = 18
        wSheet.Range("A1:A100").ColumnWidth = 8.6
        wSheet.Range("B1:B100").ColumnWidth = 30
        wSheet.Range("C1:C100").ColumnWidth = 8.5
        wSheet.Range("D1:D100").ColumnWidth = 9.5
        wSheet.Range("E1:E100").ColumnWidth = 8
        wSheet.Range("F1:F100").ColumnWidth = 40
        'wSheet.Range("A1:F1").Font.Bold = False
        wSheet.Range("A1:F200").WrapText = True
        wSheet.Range("A1:F1").HorizontalAlignment = xlCenter
        wSheet.Range("A1:F200").VerticalAlignment = xlCenter
    End With
    
    Me.MousePointer = vbDefault
    Excel.Visible = True
End Sub

Private Sub CmdFlanges_Click()
    GridFittings.Visible = False: GridHR.Visible = False:    frmmain.StatusBar1.Panels(1).text = "Stock Statement Fittings "
    GridOA.Visible = False
    GridDom.Visible = False
    Gridsales.Visible = False
    Grid.Visible = True
      GridPO.Visible = False
      GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    Dim mRecordSet As New ADODB.Recordset
    ''Execute
    If FindValue("Select isnull(Name,'') from Sysobjects where name = 'TempabcStockD'") <> "" Then
        CnnDatabase.Execute "Drop Table TempabcStockD"
    End If
    If FindValue("Select isnull(Name,'') from Sysobjects where name = 'TempStockDTot1'") <> "" Then
        CnnDatabase.Execute "Drop Table TempStockDTot1"
    End If
    If FindValue("Select isnull(Name,'') from Sysobjects where name = 'TempStockDTot'") <> "" Then
        CnnDatabase.Execute "Drop Table TempStockDTot"
    End If
    
    
    Dim mStr As String
    
'    mStr = " Select Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk,Round(Cast(isnull(SUM(Qty),0) as Money),2) as Opening,Round(Cast(isnull(Sum(Qty2),0) as Money),0) as Opening2,Cast(0 as Money) as PurchaseQty," _
'                & " Cast(0 as Money) as PurchaseQty2 , Cast(0 as Money) as SalesQty ,Cast(0 as Money) as SalesQty2,0 as SalesReturn,0 as SalesReturn2,Cast(0 as Money) as PR,Cast(0 as Money) as Pr2 " _
'                & " into TempABCStockD from Stock Where Code in (Select code from itemmaster i where grp in " _
'                & " ('100573')) And Branch in ('HO') And NotInStock = 0 and LEFT(Authorise,1) ='A'  And DocDate<'31-Oct-2017'  And TYPE = 'IPX'" _
'                & "  group by Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk "
    
    mStr = " Select Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk,isnull(SUM(Qty),0) as Opening,isnull(Sum(Qty2),0) as Opening2,0 as PurchaseQty," _
         & " 0 PurchaseQty2 , 0 SalesQty ,0 SalesQty2,0 as SalesReturn,0 as SalesReturn2,0 as PReturn,0 as pReturn2 " _
         & " into TempABCStockD from Stock Where Code in (Select code from itemmaster i where grp in " _
         & " ('100573')) And Branch in ('HO') And NotInStock = 0 and LEFT(Authorise,1) ='A'  And DocDate<'31-oct-2017'  And TYPE = 'IPX' " _
         & " group by Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk "
    
    CnnDatabase.Execute mStr
 
'    mStr = " Insert into tempabcstockD " _
'           & "      Select Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk,0,0,ISNULL(sum(Qty),0) as PurchaseQty2,ISNULL(SUM(Qty2),0) as PurchaseQyt2," _
'           & "      0,0,0,0,Cast(0 as Money) as PR,Cast(0 as Money) as Pr2 from Stock Where Code in (Select code from itemmaster i where grp in ('100573')) " _
'           & "      And Branch in ('HO') And NotInStock = 0 and LEFT(Authorise,1) ='A' And DocDate between '31-Oct-2017' And GetDate() " _
'           & "      And Subtype in ('IC') and Qty>0 And QCDone =1  group by Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk "
    
    mStr = "     Insert into tempabcstockD " _
         & " Select Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk,0,0,ISNULL(sum(Qty),0) as PurchaseQty2,ISNULL(SUM(Qty2),0) as PurchaseQyt2," _
         & " 0,0,0,0,0,0 from Stock Where Code in (Select code from itemmaster i where grp in " _
         & " ('100573')) And Branch in ('HO') And NotInStock = 0 and LEFT(Authorise,1) ='A' And DocDate between '31-Oct-2017' And Replace(Convert(varchar(11), getdate(), 113),' ','-') " _
         & " And Subtype in ('IC') and Qty>0   group by Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk "
    
    CnnDatabase.Execute mStr
 
 
'    mStr = " Insert into tempabcstockD Select Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk,0,0,0,0," _
'          & " ISNULL(sum(Qty),0) as sales,ISNULL(sum(Qty2),0) as sales2,0,0,Cast(0 as Money) as PR,Cast(0 as Money) as Pr2 from Stock Where Code in (Select code from itemmaster i where grp in('100573'))" _
'          & " And Branch in ('HO') and LEFT(Authorise,1) ='A' And DocDate between '31-Oct-2017' And GetDate() " _
'          & "  And Subtype in ('RS','XS') group by Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk"
     
    mStr = "Insert into tempabcstockD " _
         & " Select Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk,0,0,0,0, " _
         & " ISNULL(sum(Abs(Qty)),0) as sales,ISNULL(sum(Abs(Qty2)),0) as sales2,0,0,0,0 from Stock Where Code in (Select code from itemmaster i where grp in " _
         & " ('100573')) " _
         & " And Branch in ('HO') and LEFT(Authorise,1) ='A'  And DocDate between '31-Oct-2017' And Replace(Convert(varchar(11), getdate(), 113),' ','-') " _
         & "  And Subtype in ('OC') group by Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk "
    
    CnnDatabase.Execute mStr
 
   mStr = "    Insert into tempabcstockD " _
     & " Select Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk,0,0,0,0,0,0," _
     & " ISNULL(sum(abs(Qty)),0) as sales,ISNULL(sum(Abs(Qty2)),0) as sales2,0,0 from Stock Where Code in (Select code from itemmaster i where grp in " _
     & " ('100573'))  And Branch in ('HO') and LEFT(Authorise,1) ='A'  And DocDate between '31-Oct-2017' And Replace(Convert(varchar(11), getdate(), 113),' ','-') " _
     & " And Subtype in ('NS') group by Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk "
    
    CnnDatabase.Execute mStr
    
   mStr = " Insert into tempabcstockD " _
         & " Select Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk,0,0,0,0,0,0, " _
        & "  0 as sales,0 as sales2,ISNULL(sum(Abs(Qty)),0) as preturn,ISNULL(sum(Abs(Qty2)),0) preturn2 from Stock Where Code in (Select code from itemmaster i where grp in " _
        & " ('100573')) " _
        & "  And Branch in ('HO') and LEFT(Authorise,1) ='A'  And DocDate between '31-Oct-2017' And Replace(Convert(varchar(11), getdate(), 113),' ','-') " _
        & "  And Subtype in ('NP') group by Stock.Code,Stock.xOd,Stock.XNOI,XSPEC,xgrade,xthk "
    
    CnnDatabase.Execute mStr
    
    
'    mStr = " Select Code ," _
'            & " Product = Isnull((Select Top 1 F012 From Addon@P Where Code = TempABCStockD.Code),'') ," _
'            & " Type = Isnull((Select Top 1 F014 From Addon@P Where Code = TempABCStockD.Code),'') ," _
'            & " SIZE1 =xNOI,SIZE2=xOD ," _
'            & " SPEC = xSpec,Grade = xGrade ,THK = xthk,Round(SUM(Opening),2) as [Opening (Kgs)],Round(SUM(Opening2),0) as [Opening (Pcs)], " _
'            & " Round(Sum(PurchaseQty),2) as [PurchaseQty (Kgs)], Round(SUM(PurchaseQty2),0) as [PurchaseQty (Pcs)]," _
'            & " Round(SUM(Abs(SalesQty)),2) as [SalesQty (Kgs)], " _
'            & " Round(SUM(Abs(salesQty2)),0) as [SalesQty (Pcs)], " _
'            & " Round(SUM(abs(preturn)),2) as [Pur Return (Kgs)], " _
'            & " Round(SUM(Abs(preturn2)),0) as [Pur Return (Pcs)], " _
'            & " Round(Round(Sum(Opening),2)+Round(Sum(PurchaseQty),2)+Round(Sum(Abs(salesReturn)),2) - (Round(Sum(Abs(SalesQty)),2)+Round(Sum(Abs(preturn)),2)),2)   as [Closing (Kgs)], " _
'            & " Round(Cast(Round(Sum(Opening2),0)+Round(Sum(PurchaseQty2),0)+Round(Sum(Abs(salesReturn2)),0) - (Round(Sum(Abs(SalesQty2)),0) + Round(Sum(Abs(preturn2)),0)) as Money),0) as [Closing (Pcs)] " _
'            & " From TempABCStockD " _
'            & " GROUP BY Code,xOD,XNOI,XSpec,xGrade,xTHK Having Round(Round(Sum(Opening),2)+Round(Sum(PurchaseQty),2)+Round(Sum(salesReturn),2)-(Round(Sum(Abs(SalesQty)),2)+Round(Sum(Abs(preturn)),2)),2) > 0 "
            
            
  mStr = " Select  Code,Product = Isnull((Select Top 1 F012 From Addon@P Where Code = TempABCStockD.Code),'') ," _
        & " Type = Isnull((Select Top 1 F014 From Addon@P Where Code = TempABCStockD.Code),'') ," _
        & " SIZE1 =xNOI,SIZE2=xOD ," _
        & " SPEC = xSpec,Grade = xGrade ,THK = xthk," _
        & " SUM(Round(cast(Opening as Money),2)) as [Opening (Kgs)],SUM(Round(Cast(Opening2 as Money),0)) as [Opening (Pcs)], " _
        & " Sum(Round(Cast(PurchaseQty as Money),2)) as [PurchaseQty (Kgs)], SUM(Round(cast(PurchaseQty2 as Money),0)) as [PurchaseQty (Pcs)]," _
        & " Sum(Round(Cast(SalesQty as Money),2)) as [SalesQty (Kgs)], SUM(Round(cast(SalesQty2 as Money),0)) as [SalesQty (Pcs)]," _
        & " SUM(Round(Cast(salesReturn as Money),2)) as [SalesReturn (Kgs)] , SUM(Round(Cast(SalesReturn2 as  Money),0)) as [SalesReturn (Pcs)]," _
        & " SUM(Round(Cast(preturn as Money),2)) as [PurReturn (Kgs)] , SUM(Round(Cast(preturn2 as  Money),0)) as [PurReturn (Pcs)]," _
        & " (SUM(Round(cast(Opening as Money),2))+Sum(Round(Cast(PurchaseQty as Money),2))+SUM(Round(Cast(salesReturn as Money),2)))- " _
        & " (SUM(Round(cast(Abs(SalesQty) as Money),2))+Sum(Round(Cast(Abs(pReturn) as Money),2))) [Closing (Kgs)], " _
        & " (SUM(Round(cast(Opening2 as Money),0))+Sum(Round(Cast(PurchaseQty2 as Money),0))+SUM(Round(Cast(salesReturn2 as Money),0)))- " _
        & " (SUM(Round(cast(Abs(SalesQty2) as Money),0))+Sum(Round(Cast(Abs(pReturn2) as Money),0))) [Closing (Pcs)] " _
        & " From TempABCStockD " _
        & " Group By Code,XOD,XNOI,XSPEC ,XGRADE,XTHK " _
        & " Having (SUM(Round(cast(Opening2 as Money),2))+Sum(Round(Cast(PurchaseQty2 as Money),2))+SUM(Round(Cast(salesReturn2 as Money),2)))- " _
        & " (SUM(Round(cast(Abs(SalesQty2) as Money),2))+Sum(Round(Cast(Abs(pReturn2) as Money),2)))> 0 "
     
     mRecordSet.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
     Grid.Clear
     Grid.Rows = 2
     Dim i As Integer
      i = 1
      Grid.MergeCells = flexMergeNever
     If mRecordSet.EOF <> True Then
        Set Grid.DataSource = mRecordSet
     Else
         Grid.Visible = False
         MsgBox "No data found ", vbOKOnly + vbInformation
     End If
     mRecordSet.Close
     Dim mTotalOpening As Double
     If Grid.Rows = 1 Then
        Grid.Height = (Grid.Rows * 2) * 550
     Else
        Grid.Height = Grid.Rows * 550
     End If
     Dim mWid As Double
     Grid.WordWrap = True
     Grid.ColWidth(0) = 0
     Grid.ColWidth(1) = 0
     Grid.ColWidth(2) = 2500
     'Grid.Cols = 5
     For i = 1 To Grid.Cols - 1
        Grid.Row = 0
        Grid.Col = i
        Grid.CellFontBold = True
        mWid = mWid + IIf(Grid.ColWidth(i) = -1, 1300, Grid.ColWidth(i))
     Next
     Dim x As Integer, Y As Integer
     For x = 1 To Grid.Rows - 1
        For Y = 0 To Grid.Cols - 1
           Grid.Row = x
           Grid.Col = Y
           Grid.CellFontBold = False
        Next
     Next
     
      mStr = " Select  Code," _
        & " SUM(Round(cast(Opening as Money),2)) as Opening,SUM(Round(Cast(Opening2 as Money),0)) as Opening2, " _
        & " Sum(Round(Cast(PurchaseQty as Money),2)) as PurchaseQty, SUM(Round(cast(PurchaseQty2 as Money),0)) as PurchaseQty2," _
        & " Sum(Round(Cast(SalesQty as Money),2)) as SalesQty, SUM(Round(cast(SalesQty2 as Money),0)) as SalesQty2," _
        & " SUM(Round(Cast(salesReturn as Money),2)) as SalesReturn,SUM(Round(Cast(SalesReturn2 as  Money),0)) as SalesReturn2," _
        & " SUM(Round(Cast(preturn as Money),2)) as PReturn,SUM(Round(Cast(preturn2 as  Money),0)) as pReturn2," _
        & " (SUM(Round(cast(Opening as Money),2))+Sum(Round(Cast(PurchaseQty as Money),2))+SUM(Round(Cast(salesReturn as Money),2)))- " _
        & " (SUM(Round(cast(Abs(SalesQty) as Money),2))+Sum(Round(Cast(Abs(pReturn) as Money),2))) ClosingKgs, " _
        & " (SUM(Round(cast(Opening2 as Money),0))+Sum(Round(Cast(PurchaseQty2 as Money),0))+SUM(Round(Cast(salesReturn2 as Money),0)))- " _
        & " (SUM(Round(cast(Abs(SalesQty2) as Money),0))+Sum(Round(Cast(Abs(pReturn2) as Money),0))) ClosingPcs " _
        & " into TempStockDTot From TempABCStockD group By Code"
     
     CnnDatabase.Execute mStr
     
     mStr = "Select * into TempStockDTot1 from TempStockDTot where ClosingPcs > 0"
     CnnDatabase.Execute mStr
    
    
   mStr = " Select  '','' ," _
        & " 'TOTAL'," _
        & " '',''," _
        & " '','' ,''," _
        & " SUM(Round(cast(Opening as Money),2)) as [Opening (Kgs)],SUM(Round(Cast(Opening2 as Money),0)) as [Opening (Pcs)], " _
        & " Sum(Round(Cast(PurchaseQty as Money),2)) as [PurchaseQty (Kgs)], SUM(Round(cast(PurchaseQty2 as Money),0)) as [PurchaseQty (Pcs)]," _
        & " Sum(Round(Cast(SalesQty as Money),2)) as [SalesQty (Kgs)], SUM(Round(cast(SalesQty2 as Money),0)) as [SalesQty (Pcs)]," _
        & " SUM(Round(Cast(salesReturn as Money),2)) as [SalesReturn (Kgs)] , SUM(Round(Cast(SalesReturn2 as  Money),0)) as [SalesReturn (Pcs)]," _
        & " SUM(Round(Cast(preturn as Money),2)) as [PurReturn (Kgs)] , SUM(Round(Cast(preturn2 as  Money),0)) as [PurReturn (Pcs)]," _
        & " (SUM(Round(cast(Opening as Money),2))+Sum(Round(Cast(PurchaseQty as Money),2))+SUM(Round(Cast(salesReturn as Money),2)))- " _
        & " (SUM(Round(cast(Abs(SalesQty) as Money),2))+Sum(Round(Cast(Abs(pReturn) as Money),2))) [Closing (Kgs)], " _
        & " (SUM(Round(cast(Opening2 as Money),0))+Sum(Round(Cast(PurchaseQty2 as Money),0))+SUM(Round(Cast(salesReturn2 as Money),0)))- " _
        & " (SUM(Round(cast(Abs(SalesQty2) as Money),0))+Sum(Round(Cast(Abs(pReturn2) as Money),0))) [Closing (Pcs)] " _
        & " From TempStockDTot1 " _
        & " Having (SUM(Round(cast(Opening2 as Money),2))+Sum(Round(Cast(PurchaseQty2 as Money),2))+SUM(Round(Cast(salesReturn2 as Money),2)))- " _
        & " (SUM(Round(cast(Abs(SalesQty2) as Money),2))+Sum(Round(Cast(Abs(pReturn2) as Money),2)))> 0 "
     
     mRecordSet.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
     Dim a As Integer
     a = Grid.Rows
     Grid.Rows = Grid.Rows + 1
     If mRecordSet.EOF <> True Then
        Do While mRecordSet.EOF <> True
           Grid.TextMatrix(a, 1) = mRecordSet.Fields(0)
           Grid.TextMatrix(a, 2) = mRecordSet.Fields(1)
           Grid.TextMatrix(a, 2) = mRecordSet.Fields(2)
           Grid.TextMatrix(a, 4) = mRecordSet.Fields(3)
           Grid.TextMatrix(a, 5) = mRecordSet.Fields(4)
           Grid.TextMatrix(a, 6) = mRecordSet.Fields(5)
           Grid.TextMatrix(a, 7) = mRecordSet.Fields(6)
           Grid.TextMatrix(a, 8) = mRecordSet.Fields(7)
           Grid.TextMatrix(a, 9) = mRecordSet.Fields(8)
           Grid.TextMatrix(a, 10) = mRecordSet.Fields(9)
           Grid.TextMatrix(a, 11) = mRecordSet.Fields(10)
           Grid.TextMatrix(a, 12) = mRecordSet.Fields(11)
           Grid.TextMatrix(a, 13) = mRecordSet.Fields(12)
           Grid.TextMatrix(a, 14) = mRecordSet.Fields(13)
           Grid.TextMatrix(a, 15) = mRecordSet.Fields(14)
           Grid.TextMatrix(a, 16) = mRecordSet.Fields(15)
           Grid.TextMatrix(a, 17) = mRecordSet.Fields(16)
           Grid.TextMatrix(a, 18) = mRecordSet.Fields(17)
           Grid.TextMatrix(a, 19) = mRecordSet.Fields(18)
           Grid.TextMatrix(a, 20) = mRecordSet.Fields(19)
           mRecordSet.MoveNext
        Loop
        mRecordSet.Close
     Else
         Grid.Visible = False
         MsgBox "No data found ", vbOKOnly + vbInformation
     End If
     'For x = 1 To Grid.Rows - 1
     For x = 0 To Grid.Cols - 1
        Grid.Row = a
        Grid.Col = x
        Grid.CellFontBold = True
        Grid.CellBackColor = &HC0FFC0
     Next
     
    ' Next
     
     Grid.Width = FrmDashBoard.Width - (CmdOABook.Width + 1000)
     Grid.Top = 100
     Grid.Left = CmdOABook.Width + 500
     Grid.Enabled = True
     Grid.ScrollBars = flexScrollBarBoth
     Grid.Height = FrmDashBoard.Height - 1000
     
End Sub
Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
  Dim ctl As Control
  
  For Each ctl In Me.Controls
    If TypeOf ctl Is MSHFlexGrid Then
      If IsOver(ctl.hwnd, Xpos, Ypos) Then FlexGridScroll ctl, MouseKeys, Rotation, Xpos, Ypos
    End If
  Next ctl
End Sub


Private Sub CmdGRN_Click()
    GridFittings.Visible = False: GridHR.Visible = False:    frmmain.StatusBar1.Panels(1).text = "GRN PENDING (RM)"
    GridPO.Visible = False
    GridOA.Visible = True
    GridDom.Visible = False
    Gridsales.Visible = True
    Gridsales.ScrollBars = flexScrollBarBoth
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Gridsales.Clear
    Gridsales.Visible = True
    GridOA.Clear
    Grid.Visible = False
    GridDom.Clear
    Dim mtype As String
    GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    mtype = ReadFile1(App.Path + "\TfatGRNType.inf")
   
    mStr = "Select Round(Sum(Abs(PENDING)),0) as Qty,Round(Sum(abs(PENDING*Rate)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending*Rate else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And YearCode = '" + mYearCode + "' And Type in (" + mtype + ") And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS') And Pending > 0 And notinstock=0"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Cols = 6
    Gridsales.Rows = 4
    Gridsales.FixedRows = 3
    Gridsales.Col = 0
    Gridsales.Row = 0
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 11
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridDots
    
    Gridsales.Width = frmmain.Width - 600
  Dim i As Integer
    For i = 1 To 3
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    Gridsales.TextMatrix(1, 2) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 3) = "CURRENT YEAR"
    Gridsales.Col = 2
    Gridsales.Row = 1
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(1) = True
    Gridsales.TextMatrix(2, 1) = " "
    Gridsales.TextMatrix(2, 2) = "GRN Pending Qty"
    Gridsales.TextMatrix(2, 3) = "Value"
    
    Gridsales.TextMatrix(2, 4) = "GRN Pending Qty"
    Gridsales.TextMatrix(2, 5) = "Value"
    
    Gridsales.TextMatrix(1, 4) = "CURRENT MONTH"
    Gridsales.TextMatrix(1, 5) = "CURRENT MONTH"
    Gridsales.Col = 4
    Gridsales.Row = 1
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(1) = True
    For i = 3 To 4
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 2
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
    Next
    
    
    Gridsales.Rows = Gridsales.Rows + 1
    
    Gridsales.TextMatrix(1, 0) = "GRN"
    
    Gridsales.Col = 0
    Gridsales.Row = 3
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10
    Gridsales.CellForeColor = vbBlack
   
    Gridsales.FixedRows = 1
    Gridsales.GridLinesFixed = flexGridNone
    'GridSales.Rows = GridSales.Rows + 1
    
    i = 4
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 1
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 2
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 3
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 4
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 5
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
     
             i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    Dim n As Integer, m As Integer
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next

    Gridsales.Height = Gridsales.Rows * 450
    For n = 1 To 4
        Gridsales.Col = n
        Gridsales.Row = i
        Gridsales.CellAlignment = flexAlignRightBottom
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    Dim Y As Integer
    For n = 3 To 3
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = vbGreen
        Next
    Next
    For n = 1 To 1
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = &HC0FFC0
        Next
    Next
    For n = 2 To 2
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = &HC0FFC0
        Next
    Next
    
    Gridsales.TextMatrix(3, 1) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(3, 2) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(3, 3) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(3, 4) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(3, 5) = "IMPORT & DOMESTIC"
    Gridsales.Col = 1
    Gridsales.Row = 3
    Gridsales.CellAlignment = flexAlignCenterTop
    Gridsales.CellBackColor = vbGreen
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(3) = True
   
    Gridsales.Row = 1
    Gridsales.Col = 1
    Gridsales.CellBackColor = &HC0FFC0
    Gridsales.CellFontBold = True
            
    Gridsales.Rows = Gridsales.Rows - 1
    
    
    
    'mStr = "Select Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS')  Group By Code Order by code desc"
    mStr = "Select Code,Round(Sum(Abs(PENDING)),0) as Qty,Round(Sum(abs(PENDING*Rate)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending*Rate else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS')  And Pending > 0  And notinstock=0  And YearCode = '" + mYearCode + "' Group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    i = 5
    Gridsales.Rows = 7
    Gridsales.FixedRows = 0
    Gridsales.FixedCols = 0
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
           Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
           Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
           Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
           Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
           Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
            Gridsales.Col = 1
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 2
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 3
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 4
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 5
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    m = 0
    
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    Gridsales.Height = Gridsales.Rows * 500
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridNone
    Gridsales.Width = frmmain.Width - 600
    m = 0
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1700
    Next
    
    Gridsales.Width = m
    GridDom.Height = GridDom.Rows * 500
    GridDom.Cols = 6
    Gridsales.ColWidth(0) = 0
    GridDom.ColWidth(0) = 0
    Gridsales.Left = 100
    GridDom.Left = 100
    GridOA.Cols = 8
    GridOA.Rows = 4
    GridOA.FixedRows = 1
    GridOA.Col = 0
    GridOA.Row = 0
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 11
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontName = "Tahoma"
    GridOA.CellFontUnderline = True
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridDots
    
    'GridOA.Width = frmmain.Width - 600
    GridOA.Width = GridDom.Width
    GridOA.Left = GridDom.Width
    GridOA.Top = GridDom.Top
    GridOA.Cols = GridDom.Cols
    'Dim i As Integer
    
    
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    
    GridOA.TextMatrix(1, 2) = "CURRENT YEAR"
    GridOA.TextMatrix(1, 3) = "CURRENT YEAR"
    GridOA.Col = 2
    GridOA.Row = 1
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    
    
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(1) = True
    
    
    GridOA.TextMatrix(2, 1) = "Code"
    GridOA.TextMatrix(2, 2) = "GRN Pending Qty"
    GridOA.TextMatrix(2, 3) = "Value"
    
    GridOA.TextMatrix(1, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 5) = "CURRENT MONTH"
    
    GridOA.TextMatrix(2, 4) = "GRN Pending Qty"
    GridOA.TextMatrix(2, 5) = "Value"
    
     
    
    GridOA.Row = 2
    GridOA.Col = 1
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    GridOA.Col = 2
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    GridOA.Col = 3
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    GridOA.Col = 4
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    GridOA.Col = 5
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    
    
    GridOA.TextMatrix(3, 1) = "IMPORT "
    GridOA.TextMatrix(3, 2) = "IMPORT "
    GridOA.TextMatrix(3, 3) = "IMPORT "
    GridOA.TextMatrix(3, 4) = "IMPORT "
    GridOA.TextMatrix(3, 5) = "IMPORT "
    GridOA.TextMatrix(3, 0) = "-"
    GridOA.MergeRow(3) = True
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 3
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    
    GridOA.Col = 4
    GridOA.Row = 1
    GridOA.CellForeColor = vbBlack
    GridOA.CellBackColor = &HC0FFC0
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(1) = True
    
    For i = 4 To 5
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    
    
    For i = 1 To GridOA.Cols - 1
        GridOA.Col = i
        GridOA.Row = 2
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 8
        GridOA.CellForeColor = vbBlack
    Next
    
    
    GridOA.Rows = GridOA.Rows + 1
    
    
    GridOA.Col = 0
    GridOA.Row = 3
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 10
    GridOA.CellForeColor = vbBlack
   
    GridOA.FixedRows = 1
    GridOA.GridLinesFixed = flexGridNone
    
    
    GridDom.Visible = True
    
     mtype = ReadFile1(App.Path + "\TfatGRNTypeImp.inf")
   
    'mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS') "
    mStr = "Select Round(Sum(Abs(PENDING)),0) as Qty,Round(Sum(abs(PENDING*Rate)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending*Rate else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS') And Pending > 0  And notinstock=0  And YearCode = '" + mYearCode + "'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    
    GridOA.Width = frmmain.Width - 600
        
    GridOA.Rows = 8
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOA.Rows = 24
    GridOA.Top = Gridsales.Top
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(4, 1) = "TOTAL"
            GridOA.Row = 4
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 4
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 4
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 4
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 4
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(4, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(4, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(4, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(4, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    i = 5
    'mStr = "Select Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS') Group By Code"
    mStr = "Select Code,Round(Sum(Abs(PENDING)),0) as Qty,Round(Sum(abs(PENDING*Rate)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending*Rate else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS')  And Pending > 0  And notinstock=0  And YearCode = '" + mYearCode + "' Group By Code "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = mRs.Fields(0)
                GridOA.TextMatrix(i, 2) = mRs.Fields(1)
                GridOA.TextMatrix(i, 3) = mRs.Fields(2)
                GridOA.TextMatrix(i, 4) = mRs.Fields(3)
                GridOA.TextMatrix(i, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    'Domestic
    'Domestic
    GridOA.TextMatrix(i, 1) = "DOMESTIC "
    GridOA.TextMatrix(i, 2) = "DOMESTIC "
    GridOA.TextMatrix(i, 3) = "DOMESTIC "
    GridOA.TextMatrix(i, 4) = "DOMESTIC "
    GridOA.TextMatrix(i, 5) = "DOMESTIC "
    GridOA.TextMatrix(i, 0) = "-"
    GridOA.MergeRow(i) = True
    For n = 1 To 5
        GridOA.Col = n
        GridOA.Row = i
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    
    mtype = ReadFile1(App.Path + "\TfatGRNTypeDom.Inf")
    'mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS') "
    mStr = "Select Round(Sum(Abs(PENDING)),0) as Qty,Round(Sum(abs(PENDING*Rate)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending*Rate else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS')  And Pending > 0  And notinstock=0  And YearCode = '" + mYearCode + "'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(i, 1) = "TOTAL"
            GridOA.Row = i
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = i
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = i
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = i
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = i
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close



    'mStr = "Select Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS') Group By Code"
    mStr = "Select Code,Round(Sum(Abs(PENDING)),0) as Qty,Round(Sum(abs(PENDING*Rate)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending*Rate else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS')  And Pending > 0  And notinstock=0  And YearCode = '" + mYearCode + "' Group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly

    'For n = i To 23
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = i
            GridOA.CellBackColor = vbWhite
        Next
    'Next
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = mRs.Fields(0)
                GridOA.TextMatrix(i, 2) = mRs.Fields(1)
                GridOA.TextMatrix(i, 3) = mRs.Fields(2)
                GridOA.TextMatrix(i, 4) = mRs.Fields(3)
                GridOA.TextMatrix(i, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
                   For m = 1 To 5
                        GridOA.Col = m
                        GridOA.Row = i
                        GridOA.CellBackColor = vbWhite
                   Next
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridOA.Rows = i
    GridOA.Width = m
    GridOA.Height = GridOA.Rows * 500
    GridOA.Top = 0
    Gridsales.Top = 0
    GridOA.Left = CmdOABook.Width + 500
    Gridsales.ColWidth(0) = 0
    GridOA.ColWidth(0) = 0
    Gridsales.Left = GridOA.Width + (CmdOABook.Width * 2) + 250
    Gridsales.Height = Gridsales.Rows * 450
    Gridsales.FixedRows = 1
    GridDom.Visible = False
    Gridsales.Width = GridOA.Width
    Gridsales.FixedCols = 1
    
    getwidthGRN
End Sub

Private Sub CmdHR_Click()
    Grid.Clear
    Grid.Rows = 4
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(3) = True
    
    GridHR.Visible = True:    frmmain.StatusBar1.Panels(1).text = "HR Reports": GridPO.Visible = False
    GridOA.Visible = False: GridOAProd.Visible = False
    Grid.Visible = False: GridDom.Visible = False:    Gridsales.Visible = False
    Grid.Visible = True: GridPO.Visible = False
    GridFittings.Visible = False
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten'") <> "" Then
        CnnDatabase.Execute "Drop Table TempDataAtten "
    End If
    
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten1'") <> "" Then
        CnnDatabase.Execute "Drop Table TempDataAtten1 "
    End If
    
    Dim mStr As String
    
    Grid.FixedCols = 1
    
    mStr = "    Select * into TempDataAtten from (Select Count(Employee.EmpID) as Total,f013 as Shift,F003 as Location,Dept.dept as Department,F007 as Division,f004 as Section,Post.Post as post,Count(Inoutdetails.EmpID) as Present,Count(Employee.Empid)-Count(Inoutdetails.EmpID) as Absent  from  employee" _
           & " left outer join Inoutdetails on Inoutdetails.empid = employee.Empid  And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)" _
           & "  inner join AddonMas on Employee.empid = AddonMas.empid" _
           & "  inner join post on post.postNo = employee.postno inner join dept on dept.deptNO = employee.Deptno" _
           & "    Where  Employee.Status ='W' And Employee.empType=1" _
           & "  Group By F003,Dept.Dept,F007,f004,Post.post,f013) as a"
    
    CnnDatabase.Execute mStr
    
    
    mStr = "Select * into TempDataAtten1 from (Select Location,Department,Division,Shift,post," _
        & " Sum(Total) as Total,Sum(Present) as Present,Sum(Absent) as Absent from tempdataatten " _
        & " Group by Location,Department,Division,Shift,post) as a "
    
    CnnDatabase.Execute mStr
    
    
    mStr = "Select Crewsize.plant,''," _
            & " Crewsize.Post, " _
            & " Sum(Crewsize.Noofworkers) as Nosworker,Sum(Total) as Total,Sum(Isnull(TempDataAtten.Present,0)) as Present,sum(Isnull(TempDataAtten.Absent,0)) as    Absent  from  Crewsize" _
            & " Left outer join Tempdataatten   On CrewSize.Plant = TempDataAtten.Location " _
            & " And  Crewsize.Division = TempDataAtten.Division  And " _
            & " CrewSize.Section = TempDataAtten.Section and " _
            & " CrewSize.Post = TempDataAtten.Post And CrewSize.Shift = TempDataAtten.Shift " _
            & " Group by Crewsize.Plant,Crewsize.Post Order By Crewsize.Plant,Crewsize.Post"
    
    Dim mRec As New ADODB.Recordset
    mRec.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Grid.Rows = 2
    Grid.Cols = 10
    Dim i As Integer
    i = 0
    Grid.TextMatrix(i, 1) = "Location "
    'Grid.TextMatrix(i, 2) = "Shift "
    Grid.TextMatrix(i, 3) = "Post "
    Grid.TextMatrix(i, 4) = "Req. Emp. "
    Grid.TextMatrix(i, 5) = "Total emp. "
    Grid.TextMatrix(i, 6) = "Pending / Excess "
    Grid.TextMatrix(i, 7) = "Present "
    Grid.TextMatrix(i, 8) = "Absent "
    'Grid.TextMatrix(i, 9) = "Leave "
    
    Dim mNosReq As Double, mNosEmp As Double, mNosPend As Double
    Dim mTotNosReq As Double, mTotNosEmp As Double, mtotNosPend As Double
    Dim mNosPresent As Double, mNosAbsent As Double, mNosLeave As Double
    Dim mTotnosPresent As Double, mTotNosAbsent As Double, mTotNosLeave As Double
    i = 1
    Dim mPlant As String
    Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                Grid.TextMatrix(i, 4) = Val(mNosReq)
                Grid.TextMatrix(i, 5) = Val(mNosEmp)
                Grid.TextMatrix(i, 6) = Val(mNosPend)
                Grid.TextMatrix(i, 7) = Val(mNosPresent)
                Grid.TextMatrix(i, 8) = Val(mNosAbsent)
                Grid.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
                i = i + 1
                Grid.Rows = Grid.Rows + 1
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 6) = Val(Grid.TextMatrix(i, 4)) - Val(Grid.TextMatrix(i, 5))
                
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                'Grid.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                For j = 1 To 9
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = vbWhite
                    Grid.CellFontBold = False
                Next
                
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                'mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(Grid.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                'mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 6))
                
            Else
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 6) = Val(Grid.TextMatrix(i, 4)) - Val(Grid.TextMatrix(i, 5))
                
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                'Grid.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                For j = 1 To 9
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = vbWhite
                    Grid.CellFontBold = False
                Next
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                'mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(Grid.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                'mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            Grid.Rows = Grid.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    
    Grid.WordWrap = True
    Grid.RowHeight(0) = 500
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 2500
    Grid.ColWidth(2) = 0
    Grid.ColWidth(3) = 1800
    Grid.ColWidth(4) = 1000
    Grid.ColWidth(5) = 1000
    Grid.ColWidth(6) = 1000
    Grid.ColWidth(7) = 800
    Grid.ColWidth(8) = 900
    'Grid.ColWidth(9) = 900
    Grid.TextMatrix(i, 4) = Val(mNosReq)
    Grid.TextMatrix(i, 5) = Val(mNosEmp)
    Grid.TextMatrix(i, 6) = Val(mNosPend)
    Grid.TextMatrix(i, 7) = Val(mNosPresent)
    Grid.TextMatrix(i, 8) = Val(mNosAbsent)
    'Grid.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
    
    i = Grid.Rows
    Grid.Rows = Grid.Rows + 1
    
    Grid.TextMatrix(i, 1) = "Grand Total "
    Grid.TextMatrix(i, 4) = Val(mTotNosReq)
    Grid.TextMatrix(i, 5) = Val(mTotNosEmp)
    Grid.TextMatrix(i, 6) = Val(mtotNosPend)
    Grid.TextMatrix(i, 7) = Val(mTotnosPresent)
    Grid.TextMatrix(i, 8) = Val(mTotNosAbsent)
    'Grid.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &H808000    'light green
                    Grid.CellFontBold = True
                    Grid.CellForeColor = vbWhite
            Next
            For j = 1 To 9
                    Grid.Row = 0
                    Grid.Col = j
                    Grid.CellBackColor = &H808000    'light green
                    Grid.CellFontBold = True
                    Grid.CellForeColor = vbWhite
            Next
            
            
            j = 1
    For i = 1 To Grid.Cols - 1
        j = j + Grid.ColWidth(i)
    Next
    Grid.Width = j + 500
    Grid.Cols = 9
    Grid.Height = FrmDashBoard.Height - 1000
    Grid.Top = 0
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(2) = False
  
    Gridsales.Visible = False
     ''''Summary
     
    mStr = " Select Crewsize.plant, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Isnull(TempDataAtten.Absent,0)) as Absent " _
        & " from Crewsize " _
        & " Left outer join Tempdataatten   On CrewSize.Plant = TempDataAtten.Location " _
            & " And  Crewsize.Division = TempDataAtten.Division  And " _
            & " CrewSize.Section = TempDataAtten.Section and " _
            & " CrewSize.Post = TempDataAtten.Post And CrewSize.Shift = TempDataAtten.Shift " _
        & " Group By CrewSize.Plant,Crewsize.Post Having Sum(isnull(Total,0)) - Sum(isnull(crewsize.NoofWorkers,0)) <> 0 Order By Crewsize.Plant"
    
    
    'Dim mRec As New ADODB.Recordset
    mRec.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridHR.Rows = 2
    GridHR.Cols = 9
    GridHR.FixedCols = 1
    i = 0
    
    GridHR.TextMatrix(i, 1) = "Location "
    GridHR.TextMatrix(i, 2) = "Post "
    GridHR.TextMatrix(i, 3) = "Req. Emp. "
    GridHR.TextMatrix(i, 4) = "Total emp. "
    GridHR.TextMatrix(i, 5) = "Pending / Excess "
    GridHR.TextMatrix(i, 6) = "Present "
    GridHR.TextMatrix(i, 7) = "Absent "
    
    mNosReq = 0: mNosEmp = 0: mNosPend = 0
    mTotNosReq = 0: mTotNosEmp = 0: mtotNosPend = 0
    mNosPresent = 0: mNosAbsent = 0: mNosLeave = 0
    mTotnosPresent = 0: mTotNosAbsent = 0: mTotNosLeave = 0
    i = 1
    
    'Dim mPlant As String
    'Dim j As Integer
    mPlant = ""
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                GridHR.TextMatrix(i, 3) = Val(mNosReq)
                GridHR.TextMatrix(i, 4) = Val(mNosEmp)
                GridHR.TextMatrix(i, 5) = Val(mNosPend)
                GridHR.TextMatrix(i, 6) = Val(mNosPresent)
                GridHR.TextMatrix(i, 7) = Val(mNosAbsent)
                'GridHR.TextMatrix(i, 8) = Val(mNosLeave)
                For j = 1 To 8
                    GridHR.Row = i
                    GridHR.Col = j
                    GridHR.CellBackColor = &HDAF3CF 'light green
                    GridHR.CellFontBold = True
                Next
                i = i + 1
                GridHR.Rows = GridHR.Rows + 1
                GridHR.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridHR.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridHR.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridHR.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                'GridHR.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridHR.TextMatrix(i, 5) = Val(GridHR.TextMatrix(i, 3)) - Val(GridHR.TextMatrix(i, 4))
                GridHR.TextMatrix(i, 6) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                GridHR.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                'GridHR.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, 0, mRec.Fields(6))
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                'mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(GridHR.TextMatrix(i, 5))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridHR.TextMatrix(i, 5))
            Else
                GridHR.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridHR.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridHR.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridHR.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridHR.TextMatrix(i, 5) = Val(GridHR.TextMatrix(i, 3)) - Val(GridHR.TextMatrix(i, 4))
                GridHR.TextMatrix(i, 6) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                GridHR.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = mNosPend + Val(GridHR.TextMatrix(i, 5))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridHR.TextMatrix(i, 5))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            Dim x As Integer
            For x = 1 To GridHR.Cols - 1
                GridHR.Col = x
                GridHR.Row = i
                GridHR.CellBackColor = vbWhite
                GridHR.CellFontBold = False
            Next
            i = i + 1
            GridHR.Rows = GridHR.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    GridHR.WordWrap = True
    GridHR.ScrollBars = flexScrollBarBoth
    GridHR.RowHeight(0) = 500
    GridHR.WordWrap = True
    GridHR.RowHeight(0) = 500
    GridHR.ColWidth(0) = 0
    GridHR.ColWidth(1) = 2500
    GridHR.ColWidth(2) = 1800
    GridHR.ColWidth(3) = 1000
    GridHR.ColWidth(4) = 1000
    GridHR.ColWidth(5) = 900
    GridHR.ColWidth(6) = 900
    GridHR.ColWidth(7) = 800
    
    GridHR.TextMatrix(i, 3) = Val(mNosReq)
    GridHR.TextMatrix(i, 4) = Val(mNosEmp)
    GridHR.TextMatrix(i, 5) = Val(mNosPend)
    GridHR.TextMatrix(i, 6) = Val(mNosPresent)
    GridHR.TextMatrix(i, 7) = Val(mNosAbsent)
    GridHR.TextMatrix(i, 8) = Val(mNosLeave)
                For j = 1 To 8
                    GridHR.Row = i
                    GridHR.Col = j
                    GridHR.CellBackColor = &HDAF3CF 'light green
                    GridHR.CellFontBold = True
                Next
                For j = 1 To 8
                    GridHR.Row = 0
                    GridHR.Col = j
                    GridHR.CellForeColor = vbWhite
                    GridHR.CellBackColor = &H808000
                    GridHR.CellFontBold = True
                Next
    i = GridHR.Rows
    GridHR.Rows = GridHR.Rows + 1
    
    GridHR.TextMatrix(i, 1) = "Grand Total "
    GridHR.TextMatrix(i, 3) = Val(mTotNosReq)
    GridHR.TextMatrix(i, 4) = Val(mTotNosEmp)
    GridHR.TextMatrix(i, 5) = Val(mtotNosPend)
    GridHR.TextMatrix(i, 6) = Val(mTotnosPresent)
    GridHR.TextMatrix(i, 7) = Val(mTotNosAbsent)
    'GridHR.TextMatrix(i, 8) = Val(mTotNosLeave)
            For j = 1 To 8
                    GridHR.Row = i
                    GridHR.Col = j
                    GridHR.CellBackColor = &H808000    'light green
                    GridHR.CellFontBold = True
                    GridHR.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To GridHR.Cols - 1
        j = j + GridHR.ColWidth(i)
    Next
    GridHR.Width = j + 500
    GridHR.Height = Grid.Height
    GridHR.Left = CmdOABook.Width + Grid.Width + 500
    GridHR.Cols = 8
    GridHR.Top = 0
    Grid.Visible = True
    GridHR.Visible = True
    Grid.Top = 0: Grid.Left = CmdOABook.Width + 500
    If Screen.Width < 15500 Then
        Grid.ColWidth(0) = 0
        Grid.ColWidth(1) = 1300
        Grid.ColWidth(2) = 0
        Grid.ColWidth(3) = 1000
        Grid.ColWidth(4) = 800
        Grid.ColWidth(5) = 800
        Grid.ColWidth(6) = 900
        Grid.ColWidth(7) = 800
        Grid.ColWidth(8) = 800
        
        GridHR.ColWidth(0) = 0
        GridHR.ColWidth(1) = 1300
        GridHR.ColWidth(2) = 1000
        GridHR.ColWidth(3) = 800
        GridHR.ColWidth(4) = 800
        GridHR.ColWidth(5) = 900
        GridHR.ColWidth(6) = 800
        GridHR.ColWidth(7) = 800
    
        
        j = 0
        For i = 1 To Grid.Cols - 1
            j = j + Grid.ColWidth(i)
        Next
        Grid.Width = j + 500
        Grid.Left = CmdOABook.Width + 300
        GridHR.Left = Grid.Width + CmdOABook.Width + 500
    End If
End Sub

Private Sub CmdIndent_Click()
    GridFittings.Visible = False:     frmmain.StatusBar1.Panels(1).text = "Indent Details"
    GridOA.Visible = False: GridOAProd.Visible = False: GridPO.Visible = False
    Grid.Visible = False: GridDom.Visible = False:    Gridsales.Visible = False
    Grid.Clear
    
    Dim mYearCode As String, mYearCodeold As String
    mYearCode = GetYearCode(Now)
    mYearCodeold = GetYearCodeOld(Now)
    Dim mRs As New ADODB.Recordset
    If FindValue("Select isnull(name,'') from sysobjects Where name = 'TmpIndAddonNew'") <> "" Then
        CnnDatabase.Execute "Drop table TmpIndAddonNew"
    End If
    CnnDatabase.Execute "Select YearCode,Branch,Type,Prefix,Srl,Sno,F002,F054,F055,F056,F057,F058,F085,F086,F087,F088     into TmpIndAddonNew from Addon@D  where type   in (Select distinct code    " _
                        & " from doctypes where subtype='IP')"
    
    Dim msql As String
    msql = ReadFile1(App.Path + "\INDENT RM SSPS.txt")
    
    
    
    If msql <> "" Then
        msql = Replace(msql, "~YearCode", mYearCode)
        mRs.Open msql, CnnDatabase, adOpenStatic, adLockReadOnly
        'Dim i As Integer
        i = 1
        Grid.Rows = 2
        Grid.Cols = 15
        
                Grid.TextMatrix(0, 1) = "SRL"
                Grid.TextMatrix(0, 2) = "GRADE"
                Grid.TextMatrix(0, 3) = "OD X THK "
                Grid.TextMatrix(0, 4) = "LENGTH"
                Grid.TextMatrix(0, 5) = "PARTY NAME"
                Grid.TextMatrix(0, 6) = "OA NO "
                Grid.TextMatrix(0, 7) = "WO NO"
                Grid.TextMatrix(0, 8) = "I QTY"
                Grid.TextMatrix(0, 9) = "ORDER QTY"
                Grid.TextMatrix(0, 10) = "PENDING "
                Grid.TextMatrix(0, 11) = "HOLD"
                Grid.TextMatrix(0, 12) = "HOLD 1"
                Grid.TextMatrix(0, 13) = "MATERIAL REQ DATE"
                Grid.TextMatrix(0, 14) = "DELIVERY DATE"
                For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = 0
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &H8000000D
                Next
                Dim mGrade As String, mOdThk As String
                Dim mIndQty As Double, mIndTotQty As Double, mPending As Double, mPendingTot As Double
                Dim mIndQtyOD As Double, mIndTotQtyOD As Double, mPendingOD As Double, mPendingTotOD As Double
                
                Dim x As Integer, Y As Integer
              '  Dim n As Integer
        If mRs.EOF <> True Then
            'Set Grid.DataSource = mRs
            Do While mRs.EOF <> True
                If mGrade = "" Then
                    Grid.TextMatrix(i, 1) = mRs!Grade
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    x = i
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                End If
                If mOdThk = "" Then
                    Grid.TextMatrix(i, 1) = mRs.Fields(2)
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    Y = i
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                End If
                
                If mOdThk <> mRs.Fields(2) And mOdThk <> "" Then
                    Grid.TextMatrix(i, 1) = mOdThk
                    mIndQtyOD = 0: mPendingOD = 0
                    For n = Y To i
                        mIndQtyOD = mIndQtyOD + Val(Grid.TextMatrix(n, 8))
                        mPendingOD = mPendingOD + Val(Grid.TextMatrix(n, 10))
                        mPendingTotOD = mPendingTotOD + Val(Grid.TextMatrix(n, 10))
                        mIndTotQtyOD = mIndTotQtyOD + Val(Grid.TextMatrix(n, 8))
                    Next
                    Grid.TextMatrix(i, 8) = mIndQtyOD
                    Grid.TextMatrix(i, 10) = mPendingOD
                    Grid.TextMatrix(i, 1) = mOdThk
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                End If
                If mGrade <> mRs!Grade And mGrade <> "" Then
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                    Grid.TextMatrix(i, 1) = mGrade
                    mIndQty = 0: mPending = 0
                    For n = x To i
                        mIndQty = mIndQty + Val(Grid.TextMatrix(n, 8))
                        mPending = mPending + Val(Grid.TextMatrix(n, 10))
                        mPendingTot = mPendingTot + Val(Grid.TextMatrix(n, 10))
                        mIndTotQty = mIndTotQty + Val(Grid.TextMatrix(n, 8))
                    Next
                    Grid.TextMatrix(i, 8) = mIndQty
                    Grid.TextMatrix(i, 10) = mPending
                    Grid.TextMatrix(i, 1) = mGrade
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                    Grid.TextMatrix(i, 1) = mRs!Grade
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                         Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    'i = i + 1
                    x = i
                    'Grid.Rows = Grid.Rows + 1
                End If
                If mOdThk <> mRs.Fields(2) And mOdThk <> "" Then
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                    Grid.TextMatrix(i, 1) = mRs.Fields(2)
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    i = i + 1
                    Y = i
                    Grid.Rows = Grid.Rows + 1
                End If
                    
                    Grid.TextMatrix(i, 1) = mRs.Fields(0)
                    Grid.TextMatrix(i, 2) = mRs.Fields(1)
                    Grid.TextMatrix(i, 3) = mRs.Fields(2)
                    Grid.TextMatrix(i, 4) = mRs.Fields(3)
                    Grid.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, "", mRs.Fields(4))
                    Grid.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
                    Grid.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
                    Grid.TextMatrix(i, 8) = mRs.Fields(7)
                    Grid.TextMatrix(i, 9) = mRs.Fields(8)
                    Grid.TextMatrix(i, 10) = mRs.Fields(9)
                    Grid.TextMatrix(i, 11) = mRs.Fields(10)
                    Grid.TextMatrix(i, 12) = mRs.Fields(11)
                    Grid.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, "", mRs.Fields(12))
                    Grid.TextMatrix(i, 14) = Left(IIf(IsNull(mRs.Fields(13)) = True, "", mRs.Fields(13)), 10)
                    mGrade = mRs!Grade
                    mOdThk = mRs.Fields(2)
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                mRs.MoveNext
            Loop
        End If
        mRs.Close
    Else
        MsgBox "Report not found ", vbOKOnly + vbInformation
    End If
        
        If mOdThk <> "" Then
                        Grid.TextMatrix(i, 1) = mOdThk
                        mIndQtyOD = 0: mPendingOD = 0
                        For n = x To i
                            mIndQtyOD = mIndQtyOD + Val(Grid.TextMatrix(n, 8))
                            mPendingOD = mPendingOD + Val(Grid.TextMatrix(n, 10))
                            mPendingTotOD = mPendingTotOD + Val(Grid.TextMatrix(n, 10))
                            mIndTotQtyOD = mIndTotQtyOD + Val(Grid.TextMatrix(n, 8))
                        Next
                        Grid.TextMatrix(i, 8) = mIndQtyOD
                        Grid.TextMatrix(i, 10) = mPendingOD
                        For n = 0 To Grid.Cols - 1
                            Grid.Col = n
                            Grid.Row = i
                            Grid.CellFontBold = True
                            Grid.CellBackColor = &HFFC0C0
                        Next
        End If
        i = i + 1
        Grid.Rows = Grid.Rows + 1
    If mGrade <> "" Then
                    Grid.TextMatrix(i, 1) = mGrade
                    mIndQty = 0: mPending = 0
                    For n = x To i
                        mIndQty = mIndQty + Val(Grid.TextMatrix(n, 8))
                        mPending = mPending + Val(Grid.TextMatrix(n, 10))
                        mPendingTot = mPendingTot + Val(Grid.TextMatrix(n, 10))
                        mIndTotQty = mIndTotQty + Val(Grid.TextMatrix(n, 8))
                    Next
                    Grid.TextMatrix(i, 8) = mIndQty
                    Grid.TextMatrix(i, 10) = mPending
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
    End If
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    Grid.TextMatrix(i, 8) = mIndTotQtyOD
    Grid.TextMatrix(i, 10) = mPendingTotOD
    Grid.TextMatrix(i, 1) = "Sub Total"
    For n = 0 To Grid.Cols - 1
        Grid.Col = n
        Grid.Row = i
        Grid.CellFontBold = True
        Grid.CellBackColor = &HFFC0C0
    Next
    
    
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    Grid.TextMatrix(i, 8) = mIndTotQty
    Grid.TextMatrix(i, 10) = mPendingTot
    Grid.TextMatrix(i, 1) = "Grand Total"
    For n = 0 To Grid.Cols - 1
        Grid.Col = n
        Grid.Row = i
        Grid.CellFontBold = True
        Grid.CellBackColor = &HFFC0C0
    Next
    
    
    Grid.Visible = True
    Grid.Left = CmdOABook.Width + 500
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 2200
    Grid.ColWidth(3) = 2200
    Grid.ColWidth(4) = 1200
    Grid.ColWidth(5) = 2500
    Grid.ColWidth(13) = 1500
    Grid.ColWidth(14) = 2500
    Grid.ColWidth(2) = 0
    Grid.ColWidth(3) = 0
    
    Grid.Width = FrmDashBoard.Width - (CmdOABook.Width + 800)
    Grid.Height = FrmDashBoard.Height - 1000
    Grid.Top = 0
    Grid.ScrollBars = flexScrollBarBoth
End Sub

Private Sub CmdMeis_Click()
    GridFittings.Visible = False: GridPO.Visible = False:      frmmain.StatusBar1.Panels(1).text = "MEIS Ledger Summary"
    GridOA.Visible = False: GridOA.Visible = False
    Grid.Visible = False: GridDom.Visible = False: GridOAProd.Visible = False
    Gridsales.Visible = False
    GridFittings.Visible = False
    Dim mYearCode As String, mYearCodeold As String
    mYearCode = GetYearCode(Now)
    mYearCodeold = GetYearCodeOld(Now)
    Dim mRs As New ADODB.Recordset
    GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    Grid.Visible = True
    Grid.Cols = 6
    Grid.Clear
    Dim mYear As String, mYearNew As String
    mYear = Right(mYearCode, 4)
    mYearNew = Val(mYear) + 1
    'Grid.Rows = 4
    'Grid.FixedRows = 3
    Grid.Col = 0
    Grid.Row = 0
    Grid.CellFontBold = True
    Grid.CellFontSize = 11
    Grid.CellForeColor = vbBlack
    Grid.CellFontName = "Tahoma"
    Grid.CellFontUnderline = True
    Grid.ColWidth(0) = 1600
    Grid.RowHeight(0) = 450
    Dim i As Integer
    For i = 1 To 3
        Grid.Col = i
        Grid.Row = 1
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
    Next
    For i = 0 To 0
        Grid.Col = i
        Grid.Row = 1
        Grid.CellBackColor = vbGreen
    Next
    If FindValue("Select isnull(name,'') from sysobjects where name = 'TmpMonthlyTable'") <> "" Then
        CnnDatabase.Execute "Drop table TmpMonthlyTable"
    End If
    mStr = " Select * into TmpMonthlyTable From (Select 'April' as mnt," _
           & " isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
           & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
           & "  Code =ledger.Code and YearCode <='" + mYearCodeold + "'),0) as op, " _
           & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) =4" _
           & "  Group By Ledger.Branch,Ledger.Code " _
           & "   Union All  Select 'May', " _
           & "   isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
           & "   isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
           & "   Code =ledger.Code and DocDate<='30-Apr-" + mYear + "'),0) as op, " _
           & "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 5 " _
           & "   Group By Ledger.Branch,Ledger.Code Union All " _
           & "   Select 'June', " _
           & "   isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
           & "   isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
           & "   Code =ledger.Code and DocDate<='31-May-" + mYear + "'),0) as op," _
           & "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 6" _
           & "   Group By Ledger.Branch,Ledger.Code Union All" _
           & "   Select 'July'," _
           & "   isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
           & "   isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
           & "   Code =ledger.Code and DocDate<='30-Jun-" + mYear + "'),0) as op," _
           & "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 7" _
           & "   Group By Ledger.Branch,Ledger.Code Union All" _
           & "   Select 'August',isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+"
            
            
           mStr = mStr + " isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
           & " Code =ledger.Code and DocDate<='31-Jul-" + mYear + "'),0) as op, " _
           & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 8 " _
           & "  Group By Ledger.Branch,Ledger.Code  Union All   Select 'September', " _
           & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
           & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
           & "  Code =ledger.Code and DocDate<='31-Aug-" + mYear + "'),0) as op, " _
           & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 9 " _
           & "  Group By Ledger.Branch,Ledger.Code " _
           & "  Union All " _
           & "  Select 'October', " _
           & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
           & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
           & "   Code =ledger.Code and DocDate<='30-sep-" + mYear + "'),0) as op, " _
           & "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 10" _
           & "   Group By Ledger.Branch,Ledger.Code " _
           & "  Union All"
            
           mStr = mStr + " Select 'November'," _
            & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
            & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
            & "  Code =ledger.Code and DocDate<='31-Oct-" + mYear + "'),0) as op, " _
            & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 11 " _
            & "  Group By Ledger.Branch,Ledger.Code " _
            & "  Union All " _
            & "  Select 'December', " _
            & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+ " _
            & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
            & "  Code =ledger.Code and DocDate<='30-Nov-" + mYear + "'),0) as op," _
            & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 12" _
            & "  Group By Ledger.Branch,Ledger.Code" _
            & "  Union All" _
            & "  Select 'January'," _
            & "  isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
            & "  isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
            & "  Code =ledger.Code and DocDate<='31-Dec-" + mYear + "'),0) as op," _
            & "  SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 1" _
            & "  Group By Ledger.Branch,Ledger.Code" _
            & "  Union All" _
            & "  Select 'February', " _
            & " isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
            & "     isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and " _
            & "    Code =ledger.Code and DocDate<='31-Jan-" + mYearNew + "'),0) as op, "
                
             mStr = mStr + "   SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 2" _
                & " Group By Ledger.Branch,Ledger.Code Union All" _
                & " Select 'March',isnull((Select Opening From LastYearBal Where Code = Ledger.Code and Branch = Ledger.Branch and YearCode ='00100000000'),0)+" _
                & " isnull((Select SUM(isnull(Debit,0))-Sum(isnull(credit,0)) From Ledger l Where Branch = Ledger.Branch and" _
                & " Code =ledger.Code and DocDate<='28-Feb-" + mYearNew + "'),0) as op," _
                & " SUM(debit) as Dr,Sum(Credit) as Cr from Ledger Where Branch ='Ho' And YearCode = '" + mYearCode + "' and code ='079119952' and MONTH(docdate) = 3" _
                & " Group By Ledger.Branch,Ledger.Code) as a"

    CnnDatabase.Execute mStr
    
    mStr = "Select mnt as Month,Round(Op,2) as Opening,Round(Dr,2) as Debit,Round(Cr,2) as Credit,Round(Op,2)+Round(Dr,2)-Round(CR,2) as Closing from TmpMonthlyTable "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Set Grid.DataSource = mRs
    End If
    mRs.Close
    
    Grid.Rows = Grid.Rows + 1
    mStr = "Select sum(Round(Dr,2)) as Debit,sum(Round(Cr,2)) as Credit from TmpMonthlyTable "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Grid.TextMatrix(Grid.Rows - 1, 1) = "TOTAL"
        Grid.TextMatrix(Grid.Rows - 1, 3) = IIf(IsNull(mRs!Debit) = True, 0, mRs!Debit)
        Grid.TextMatrix(Grid.Rows - 1, 4) = IIf(IsNull(mRs!Credit) = True, 0, mRs!Credit)
        Grid.Col = 1
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
        Grid.Col = 2
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
        Grid.Col = 3
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
        Grid.Col = 4
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
        Grid.Col = 5
        Grid.Row = Grid.Rows - 1
        Grid.CellBackColor = &H8000000F
    End If
    mRs.Close
    
    
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 2000
    Grid.ColWidth(2) = 2000
    Grid.ColWidth(3) = 2000
    Grid.ColWidth(4) = 2000
    Grid.ColWidth(5) = 2000
    Grid.Width = 5 * 2200
    
    For i = 0 To Grid.Cols - 1
        Grid.Col = i
        Grid.Row = 0
        Grid.CellBackColor = vbGreen
        Grid.Font.Bold = True
    Next
    Grid.Height = Grid.Rows * 550
    Grid.Left = CmdOABook.Width + 500
    Grid.Visible = True
    Grid.Top = 0
End Sub

Private Sub CmdMonsales_Click()
GridFittings.Visible = False: frmmain.StatusBar1.Panels(1).text = "MONTHLY SALES"
GridDom.Visible = False: GridPO.Visible = False
Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim mOatype As String
    mYearCode = GetYearCode(Now)
    Gridsales.Clear
    GridOA.Clear
    GridOA.Visible = False
    Grid.Visible = False
    GridOAProd.Clear
   ' mOAtype = ReadFile1(App.Path + "\TfatOAType.inf")
'     mStr = " Select 'Total' ," _
'     & " Round(Sum((TotQty)),0) as Qty,Round(Sum(amt1),0) as Amt, " _
'     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(TotQty) Else 0 End),0) as AprTot, " _
'     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt1) Else 0 End),0) as Apramt," _
'    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(TotQty) Else 0 End),0) as MayTot," _
'    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt1) Else 0 End),0) as Mayamt," _
'    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(TotQty) Else 0 End),0) as JunTot," _
'    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt1) Else 0 End),0) as Junamt," _
'    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(TotQty) Else 0 End),0) as JulyTot," _
'    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt1) Else 0 End),0) as Julyamt," _
'    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(TotQty) Else 0 End),0) as AugTot," _
'    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt1) Else 0 End),0) as Augamt," _
'    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(TotQty) Else 0 End),0) as SepTot," _
'    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt1) Else 0 End),0) as Sepamt," _
'    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(totQty) Else 0 End),0) as OctTot," _
'    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(amt1) Else 0 End),0) as Octamt," _
'    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(totqty) Else 0 End),0) as NovTot," _
'    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt1) Else 0 End),0) as Novamt," _
'    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(totQty) Else 0 End),0) as DecTot," _
'    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt1) Else 0 End),0) as Decamt," _
'    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(totQty) Else 0 End),0) as JanTot," _
'    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())+ 1  Then Abs(amt1) Else 0 End),0) as Janamt," _
'    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(totQty) Else 0 End),0) as FebTot," _
'    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())+1  Then Abs(amt1) Else 0 End),0) as Febamt," _
'    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate()) + 1 Then Abs(totQty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())+1  Then Abs(amt1) Else 0 End),0) as Maramt     from Sales  Where Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And Type in ('SAL','EXS')  "
    
    
      mStr = " Select 'TOTAL' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & "  Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & "  Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & "  Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & "  Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & "  Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & "  Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & "  Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & "  Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & "  Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & "  Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & "  Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & "  Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & "  Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & "  Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & "  Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & "  Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & "  Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & "  Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & "  Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & "  Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'   Then abs(taxable) Else 0 End),0) as Febamt," _
    & "  Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt from Stock  Where Yearcode = '" + mYearCode + "' And Type in ('SAL','EXS') And branch='HO'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0)"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Cols = 28
    Gridsales.Rows = 4
    Gridsales.FixedRows = 3
    Gridsales.Col = 0
    Gridsales.Row = 0
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 11
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 300
    Gridsales.GridLinesFixed = flexGridDots
    
    Gridsales.Width = frmmain.Width - 600
        
    Dim i As Integer
    
    
    For i = 1 To 3
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    Gridsales.TextMatrix(1, 1) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 2) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 3) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 4) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 5) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 6) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 7) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 8) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 9) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 10) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 11) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 12) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 13) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 14) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 15) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 16) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 17) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 18) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 19) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 20) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 21) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 22) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 23) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 24) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 25) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 26) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 27) = "CURRENT YEAR"
    Gridsales.Col = 2
    Gridsales.Row = 1
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(1) = True
    
    
    
    Gridsales.TextMatrix(2, 2) = "Total"
    Gridsales.TextMatrix(2, 3) = "Total"
    
    Gridsales.Col = 2
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(2) = True
    
    Gridsales.TextMatrix(3, 2) = "Qty"
    Gridsales.TextMatrix(3, 3) = "Value"
    
    
    Gridsales.TextMatrix(2, 4) = "April"
    Gridsales.TextMatrix(2, 5) = "April"
    
    Gridsales.Col = 4
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(2) = True
    
    Gridsales.TextMatrix(3, 4) = "Qty"
    Gridsales.TextMatrix(3, 5) = "Value"
    
    
    Gridsales.TextMatrix(2, 6) = "May"
    Gridsales.TextMatrix(2, 7) = "May"
    
    Gridsales.Col = 6
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 8) = "June"
    Gridsales.TextMatrix(2, 9) = "June"
    
    Gridsales.Col = 8
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 10) = "July"
    Gridsales.TextMatrix(2, 11) = "July"
    
    Gridsales.Col = 10
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 12) = "August"
    Gridsales.TextMatrix(2, 13) = "August"
    
    Gridsales.Col = 12
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 14) = "September"
    Gridsales.TextMatrix(2, 15) = "September"
    
    Gridsales.Col = 14
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 16) = "October"
    Gridsales.TextMatrix(2, 17) = "October"
    
    Gridsales.Col = 16
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 18) = "November"
    Gridsales.TextMatrix(2, 19) = "November"
    
    Gridsales.Col = 18
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 20) = "December"
    Gridsales.TextMatrix(2, 21) = "December"
    
    Gridsales.Col = 20
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 22) = "January"
    Gridsales.TextMatrix(2, 23) = "January"
    
    Gridsales.Col = 22
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 24) = "February"
    Gridsales.TextMatrix(2, 25) = "February"
    
    Gridsales.Col = 24
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 26) = "March"
    Gridsales.TextMatrix(2, 27) = "March"
    
    Gridsales.Col = 26
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    
    
    Gridsales.TextMatrix(3, 6) = "Qty"
    Gridsales.TextMatrix(3, 7) = "Value"
    Gridsales.TextMatrix(3, 8) = "Qty"
    Gridsales.TextMatrix(3, 9) = "Value"
    Gridsales.TextMatrix(3, 10) = "Qty"
    Gridsales.TextMatrix(3, 11) = "Value"
    Gridsales.TextMatrix(3, 12) = "Qty"
    Gridsales.TextMatrix(3, 13) = "Value"
    Gridsales.TextMatrix(3, 14) = "Qty"
    Gridsales.TextMatrix(3, 15) = "Value"
    Gridsales.TextMatrix(3, 16) = "Qty"
    Gridsales.TextMatrix(3, 17) = "Value"
    Gridsales.TextMatrix(3, 18) = "Qty"
    Gridsales.TextMatrix(3, 19) = "Value"
    Gridsales.TextMatrix(3, 20) = "Qty"
    Gridsales.TextMatrix(3, 21) = "Value"
    Gridsales.TextMatrix(3, 22) = "Qty"
    Gridsales.TextMatrix(3, 23) = "Value"
    Gridsales.TextMatrix(3, 24) = "Qty"
    Gridsales.TextMatrix(3, 25) = "Value"
    Gridsales.TextMatrix(3, 26) = "Qty"
    Gridsales.TextMatrix(3, 27) = "Value"
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 2
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellBackColor = &HFFFFC0
    Next
    
    
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 3
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellBackColor = &HFFFFC0
    Next
    
    Gridsales.Rows = Gridsales.Rows + 1
    'GridSales.BorderStyle = flexBorderSingle
    
    Gridsales.Col = 0
    Gridsales.Row = 3
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10
    Gridsales.CellForeColor = vbBlack
   
    Gridsales.FixedRows = 2
    Gridsales.GridLinesFixed = flexGridNone
     
    Gridsales.Rows = 6
    Gridsales.TextMatrix(4, 1) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 2) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 3) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 4) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 5) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 6) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 7) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 8) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 9) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 10) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 11) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 12) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 13) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 14) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 15) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 16) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 17) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 18) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 19) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 20) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 21) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 22) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 23) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 24) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 25) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 26) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(4, 27) = "EXPOERT & DOMESTIC"
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(4) = True
    
    For n = 1 To Gridsales.Cols - 1
        Gridsales.Row = 4
        Gridsales.Col = n
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellFontBold = True
        Gridsales.CellBackColor = vbGreen
        Gridsales.CellAlignment = flexAlignCenterTop
    Next
    
    
    
    Gridsales.Rows = 6
    i = 5
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.Col = 1
            Gridsales.Row = i
            Gridsales.CellFontBold = True
                Gridsales.CellBackColor = &HC0C0C0
            
            For n = 2 To Gridsales.Cols - 1
                Gridsales.TextMatrix(i, n) = IIf(IsNull(mRs.Fields(n - 1)) = True, 0, mRs.Fields(n - 1))
                Gridsales.Col = n
                Gridsales.Row = i
                Gridsales.CellFontBold = True
                Gridsales.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    mStr = " Select Case When Code Like 'SSFC%' Then 'Flanges' Else Code End as Code ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Type in ('SAL','EXS') And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSWET','SSSET','SSWT') and branch='HO'   And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0) group By Code Order By Code"
    Gridsales.Rows = Gridsales.Rows + 6
            Gridsales.TextMatrix(i, 1) = "SSPS"
            Gridsales.TextMatrix(i + 1, 1) = "SSTS & SSUS"
            Gridsales.TextMatrix(i + 2, 1) = "SSBS"
            Gridsales.TextMatrix(i + 3, 1) = "E.P.SEAMLESS"
            Gridsales.TextMatrix(i + 4, 1) = "E.P.WELDED"
            Gridsales.TextMatrix(i + 5, 1) = "WELDED"
            Gridsales.TextMatrix(i + 6, 1) = "FLANGES"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
         If mRs.Fields(0) = "SSPS" Then
            Gridsales.TextMatrix(i, 2) = Val(Gridsales.TextMatrix(i, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i, 3) = Val(Gridsales.TextMatrix(i, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i, 4) = Val(Gridsales.TextMatrix(i, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i, 5) = Val(Gridsales.TextMatrix(i, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i, 6) = Val(Gridsales.TextMatrix(i, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i, 7) = Val(Gridsales.TextMatrix(i, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i, 8) = Val(Gridsales.TextMatrix(i, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i, 9) = Val(Gridsales.TextMatrix(i, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i, 10) = Val(Gridsales.TextMatrix(i, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i, 11) = Val(Gridsales.TextMatrix(i, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i, 12) = Val(Gridsales.TextMatrix(i, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i, 13) = Val(Gridsales.TextMatrix(i, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i, 14) = Val(Gridsales.TextMatrix(i, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i, 15) = Val(Gridsales.TextMatrix(i, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i, 16) = Val(Gridsales.TextMatrix(i, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i, 17) = Val(Gridsales.TextMatrix(i, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i, 18) = Val(Gridsales.TextMatrix(i, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i, 19) = Val(Gridsales.TextMatrix(i, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i, 20) = Val(Gridsales.TextMatrix(i, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i, 21) = Val(Gridsales.TextMatrix(i, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i, 22) = Val(Gridsales.TextMatrix(i, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i, 23) = Val(Gridsales.TextMatrix(i, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i, 24) = Val(Gridsales.TextMatrix(i, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i, 25) = Val(Gridsales.TextMatrix(i, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i, 26) = Val(Gridsales.TextMatrix(i, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i, 27) = Val(Gridsales.TextMatrix(i, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
            Gridsales.TextMatrix(i + 1, 2) = Val(Gridsales.TextMatrix(i + 1, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 1, 3) = Val(Gridsales.TextMatrix(i + 1, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 1, 4) = Val(Gridsales.TextMatrix(i + 1, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 1, 5) = Val(Gridsales.TextMatrix(i + 1, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 1, 6) = Val(Gridsales.TextMatrix(i + 1, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 1, 7) = Val(Gridsales.TextMatrix(i + 1, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 1, 8) = Val(Gridsales.TextMatrix(i + 1, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 1, 9) = Val(Gridsales.TextMatrix(i + 1, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 1, 10) = Val(Gridsales.TextMatrix(i + 1, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 1, 11) = Val(Gridsales.TextMatrix(i + 1, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 1, 12) = Val(Gridsales.TextMatrix(i + 1, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 1, 13) = Val(Gridsales.TextMatrix(i + 1, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 1, 14) = Val(Gridsales.TextMatrix(i + 1, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 1, 15) = Val(Gridsales.TextMatrix(i + 1, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 1, 16) = Val(Gridsales.TextMatrix(i + 1, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 1, 17) = Val(Gridsales.TextMatrix(i + 1, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 1, 18) = Val(Gridsales.TextMatrix(i + 1, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 1, 19) = Val(Gridsales.TextMatrix(i + 1, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 1, 20) = Val(Gridsales.TextMatrix(i + 1, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 1, 21) = Val(Gridsales.TextMatrix(i + 1, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 1, 22) = Val(Gridsales.TextMatrix(i + 1, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 1, 23) = Val(Gridsales.TextMatrix(i + 1, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 1, 24) = Val(Gridsales.TextMatrix(i + 1, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 1, 25) = Val(Gridsales.TextMatrix(i + 1, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 1, 26) = Val(Gridsales.TextMatrix(i + 1, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 1, 27) = Val(Gridsales.TextMatrix(i + 1, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSBS" Then
            Gridsales.TextMatrix(i + 2, 2) = Val(Gridsales.TextMatrix(i + 2, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 2, 3) = Val(Gridsales.TextMatrix(i + 2, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 2, 4) = Val(Gridsales.TextMatrix(i + 2, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 2, 5) = Val(Gridsales.TextMatrix(i + 2, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 2, 6) = Val(Gridsales.TextMatrix(i + 2, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 2, 7) = Val(Gridsales.TextMatrix(i + 2, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 2, 8) = Val(Gridsales.TextMatrix(i + 2, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 2, 9) = Val(Gridsales.TextMatrix(i + 2, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 2, 10) = Val(Gridsales.TextMatrix(i + 2, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 2, 11) = Val(Gridsales.TextMatrix(i + 2, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 2, 12) = Val(Gridsales.TextMatrix(i + 2, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 2, 13) = Val(Gridsales.TextMatrix(i + 2, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 2, 14) = Val(Gridsales.TextMatrix(i + 2, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 2, 15) = Val(Gridsales.TextMatrix(i + 2, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 2, 16) = Val(Gridsales.TextMatrix(i + 2, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 2, 17) = Val(Gridsales.TextMatrix(i + 2, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 2, 18) = Val(Gridsales.TextMatrix(i + 2, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 2, 19) = Val(Gridsales.TextMatrix(i + 2, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 2, 20) = Val(Gridsales.TextMatrix(i + 2, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 2, 21) = Val(Gridsales.TextMatrix(i + 2, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 2, 22) = Val(Gridsales.TextMatrix(i + 2, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 2, 23) = Val(Gridsales.TextMatrix(i + 2, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 2, 24) = Val(Gridsales.TextMatrix(i + 2, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 2, 25) = Val(Gridsales.TextMatrix(i + 2, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 2, 26) = Val(Gridsales.TextMatrix(i + 2, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 2, 27) = Val(Gridsales.TextMatrix(i + 2, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSEST" Or mRs.Fields(0) = "SSSET" Then
            Gridsales.TextMatrix(i + 3, 2) = Val(Gridsales.TextMatrix(i + 3, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 3, 3) = Val(Gridsales.TextMatrix(i + 3, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 3, 4) = Val(Gridsales.TextMatrix(i + 3, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 3, 5) = Val(Gridsales.TextMatrix(i + 3, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 3, 6) = Val(Gridsales.TextMatrix(i + 3, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 3, 7) = Val(Gridsales.TextMatrix(i + 3, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 3, 8) = Val(Gridsales.TextMatrix(i + 3, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 3, 9) = Val(Gridsales.TextMatrix(i + 3, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 3, 10) = Val(Gridsales.TextMatrix(i + 3, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 3, 11) = Val(Gridsales.TextMatrix(i + 3, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 3, 12) = Val(Gridsales.TextMatrix(i + 3, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 3, 13) = Val(Gridsales.TextMatrix(i + 3, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 3, 14) = Val(Gridsales.TextMatrix(i + 3, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 3, 15) = Val(Gridsales.TextMatrix(i + 3, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 3, 16) = Val(Gridsales.TextMatrix(i + 3, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 3, 17) = Val(Gridsales.TextMatrix(i + 3, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 3, 18) = Val(Gridsales.TextMatrix(i + 3, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 3, 19) = Val(Gridsales.TextMatrix(i + 3, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 3, 20) = Val(Gridsales.TextMatrix(i + 3, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 3, 21) = Val(Gridsales.TextMatrix(i + 3, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 3, 22) = Val(Gridsales.TextMatrix(i + 3, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 3, 23) = Val(Gridsales.TextMatrix(i + 3, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 3, 24) = Val(Gridsales.TextMatrix(i + 3, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 3, 25) = Val(Gridsales.TextMatrix(i + 3, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 3, 26) = Val(Gridsales.TextMatrix(i + 3, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 3, 27) = Val(Gridsales.TextMatrix(i + 3, 27)) + mRs.Fields(26)
            
         ElseIf mRs.Fields(0) = "SSWET" Then
            
            Gridsales.TextMatrix(i + 4, 2) = Val(Gridsales.TextMatrix(i + 4, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 4, 3) = Val(Gridsales.TextMatrix(i + 4, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 4, 4) = Val(Gridsales.TextMatrix(i + 4, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 4, 5) = Val(Gridsales.TextMatrix(i + 4, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 4, 6) = Val(Gridsales.TextMatrix(i + 4, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 4, 7) = Val(Gridsales.TextMatrix(i + 4, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 4, 8) = Val(Gridsales.TextMatrix(i + 4, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 4, 9) = Val(Gridsales.TextMatrix(i + 4, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 4, 10) = Val(Gridsales.TextMatrix(i + 4, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 4, 11) = Val(Gridsales.TextMatrix(i + 4, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 4, 12) = Val(Gridsales.TextMatrix(i + 4, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 4, 13) = Val(Gridsales.TextMatrix(i + 4, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 4, 14) = Val(Gridsales.TextMatrix(i + 4, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 4, 15) = Val(Gridsales.TextMatrix(i + 4, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 4, 16) = Val(Gridsales.TextMatrix(i + 4, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 4, 17) = Val(Gridsales.TextMatrix(i + 4, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 4, 18) = Val(Gridsales.TextMatrix(i + 4, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 4, 19) = Val(Gridsales.TextMatrix(i + 4, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 4, 20) = Val(Gridsales.TextMatrix(i + 4, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 4, 21) = Val(Gridsales.TextMatrix(i + 4, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 4, 22) = Val(Gridsales.TextMatrix(i + 4, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 4, 23) = Val(Gridsales.TextMatrix(i + 4, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 4, 24) = Val(Gridsales.TextMatrix(i + 4, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 4, 25) = Val(Gridsales.TextMatrix(i + 4, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 4, 26) = Val(Gridsales.TextMatrix(i + 4, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 4, 27) = Val(Gridsales.TextMatrix(i + 4, 27)) + mRs.Fields(26)
        ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Or mRs.Fields(0) = "SSWST" Then
            
            Gridsales.TextMatrix(i + 5, 2) = Val(Gridsales.TextMatrix(i + 5, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 5, 3) = Val(Gridsales.TextMatrix(i + 5, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 5, 4) = Val(Gridsales.TextMatrix(i + 5, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 5, 5) = Val(Gridsales.TextMatrix(i + 5, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 5, 6) = Val(Gridsales.TextMatrix(i + 5, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 5, 7) = Val(Gridsales.TextMatrix(i + 5, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 5, 8) = Val(Gridsales.TextMatrix(i + 5, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 5, 9) = Val(Gridsales.TextMatrix(i + 5, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 5, 10) = Val(Gridsales.TextMatrix(i + 5, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 5, 11) = Val(Gridsales.TextMatrix(i + 5, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 5, 12) = Val(Gridsales.TextMatrix(i + 5, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 5, 13) = Val(Gridsales.TextMatrix(i + 5, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 5, 14) = Val(Gridsales.TextMatrix(i + 5, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 5, 15) = Val(Gridsales.TextMatrix(i + 5, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 5, 16) = Val(Gridsales.TextMatrix(i + 5, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 5, 17) = Val(Gridsales.TextMatrix(i + 5, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 5, 18) = Val(Gridsales.TextMatrix(i + 5, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 5, 19) = Val(Gridsales.TextMatrix(i + 5, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 5, 20) = Val(Gridsales.TextMatrix(i + 5, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 5, 21) = Val(Gridsales.TextMatrix(i + 5, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 5, 22) = Val(Gridsales.TextMatrix(i + 5, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 5, 23) = Val(Gridsales.TextMatrix(i + 5, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 5, 24) = Val(Gridsales.TextMatrix(i + 5, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 5, 25) = Val(Gridsales.TextMatrix(i + 5, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 5, 26) = Val(Gridsales.TextMatrix(i + 5, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 5, 27) = Val(Gridsales.TextMatrix(i + 5, 27)) + mRs.Fields(26)
        ElseIf mRs.Fields(0) = "Flanges" Then
            Gridsales.TextMatrix(i + 6, 2) = Val(Gridsales.TextMatrix(i + 6, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 6, 3) = Val(Gridsales.TextMatrix(i + 6, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 6, 4) = Val(Gridsales.TextMatrix(i + 6, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 6, 5) = Val(Gridsales.TextMatrix(i + 6, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 6, 6) = Val(Gridsales.TextMatrix(i + 6, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 6, 7) = Val(Gridsales.TextMatrix(i + 6, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 6, 8) = Val(Gridsales.TextMatrix(i + 6, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 6, 9) = Val(Gridsales.TextMatrix(i + 6, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 6, 10) = Val(Gridsales.TextMatrix(i + 6, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 6, 11) = Val(Gridsales.TextMatrix(i + 6, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 6, 12) = Val(Gridsales.TextMatrix(i + 6, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 6, 13) = Val(Gridsales.TextMatrix(i + 6, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 6, 14) = Val(Gridsales.TextMatrix(i + 6, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 6, 15) = Val(Gridsales.TextMatrix(i + 6, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 6, 16) = Val(Gridsales.TextMatrix(i + 6, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 6, 17) = Val(Gridsales.TextMatrix(i + 6, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 6, 18) = Val(Gridsales.TextMatrix(i + 6, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 6, 19) = Val(Gridsales.TextMatrix(i + 6, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 6, 20) = Val(Gridsales.TextMatrix(i + 6, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 6, 21) = Val(Gridsales.TextMatrix(i + 6, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 6, 22) = Val(Gridsales.TextMatrix(i + 6, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 6, 23) = Val(Gridsales.TextMatrix(i + 6, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 6, 24) = Val(Gridsales.TextMatrix(i + 6, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 6, 25) = Val(Gridsales.TextMatrix(i + 6, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 6, 26) = Val(Gridsales.TextMatrix(i + 6, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 6, 27) = Val(Gridsales.TextMatrix(i + 6, 27)) + mRs.Fields(26)
         End If
         ''SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar'
         mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    
    'Sales Fittings
    Gridsales.Rows = Gridsales.Rows + 1
    i = Gridsales.Rows - 1
    mStr = " Select 'Fittings' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Type in ('SAL','EXS') And Code in (Select Code From Itemmaster i where grp in ('100573')) and branch='HO'   And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Gridsales.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Gridsales.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Gridsales.TextMatrix(i, 8) = IIf(IsNull(mRs.Fields(7)) = True, 0, mRs.Fields(7))
            Gridsales.TextMatrix(i, 9) = IIf(IsNull(mRs.Fields(8)) = True, 0, mRs.Fields(8))
            Gridsales.TextMatrix(i, 10) = IIf(IsNull(mRs.Fields(9)) = True, 0, mRs.Fields(9))
            Gridsales.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, 0, mRs.Fields(10))
            Gridsales.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, 0, mRs.Fields(11))
            Gridsales.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, 0, mRs.Fields(12))
            Gridsales.TextMatrix(i, 14) = IIf(IsNull(mRs.Fields(13)) = True, 0, mRs.Fields(13))
            Gridsales.TextMatrix(i, 15) = IIf(IsNull(mRs.Fields(14)) = True, 0, mRs.Fields(14))
            Gridsales.TextMatrix(i, 16) = IIf(IsNull(mRs.Fields(15)) = True, 0, mRs.Fields(15))
            Gridsales.TextMatrix(i, 17) = IIf(IsNull(mRs.Fields(16)) = True, 0, mRs.Fields(16))
            Gridsales.TextMatrix(i, 18) = IIf(IsNull(mRs.Fields(17)) = True, 0, mRs.Fields(17))
            Gridsales.TextMatrix(i, 19) = IIf(IsNull(mRs.Fields(18)) = True, 0, mRs.Fields(18))
            Gridsales.TextMatrix(i, 20) = IIf(IsNull(mRs.Fields(19)) = True, 0, mRs.Fields(19))
            Gridsales.TextMatrix(i, 21) = IIf(IsNull(mRs.Fields(20)) = True, 0, mRs.Fields(20))
            Gridsales.TextMatrix(i, 22) = IIf(IsNull(mRs.Fields(21)) = True, 0, mRs.Fields(21))
            Gridsales.TextMatrix(i, 23) = IIf(IsNull(mRs.Fields(22)) = True, 0, mRs.Fields(22))
            Gridsales.TextMatrix(i, 24) = IIf(IsNull(mRs.Fields(23)) = True, 0, mRs.Fields(23))
            Gridsales.TextMatrix(i, 25) = IIf(IsNull(mRs.Fields(24)) = True, 0, mRs.Fields(24))
            Gridsales.TextMatrix(i, 26) = IIf(IsNull(mRs.Fields(25)) = True, 0, mRs.Fields(25))
            Gridsales.TextMatrix(i, 27) = IIf(IsNull(mRs.Fields(26)) = True, 0, mRs.Fields(26))
            
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
   
    For i = 1 To Gridsales.Rows - 1
        For n = 1 To Gridsales.Cols - 1
            Gridsales.ColWidth(n) = 1200
            If i > 5 Then
            Gridsales.Row = i
            Gridsales.Col = n
            Gridsales.CellBackColor = vbWhite
            End If
        Next
    Next
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(i) = TextWidth(Gridsales.TextMatrix(5, i)) + 500
    Next
    getMonthlySales
    
    Gridsales.Width = FrmDashBoard.Width - (CmdOABook.Width + 800)
    GridOAProd.Width = Gridsales.Width
    Gridsales.ScrollBars = flexScrollBarBoth
    GridOAProd.ScrollBars = flexScrollBarBoth
    GridOAProd.Height = FrmDashBoard.Height - (Gridsales.Height + 500)
    GridOAProd.Top = Gridsales.Height
    Gridsales.Top = Gridsales.Top - 400
End Sub
Private Function getMonthlySales()
    'previous sales
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim mOatype As String

    mYearCode = GetYearCodeOld(Now)
    mStr = " Select 'TOTAL' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'   Then abs(taxable) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Branch ='HO' And Type in ('SAL','EXS') and unit<>'oth' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0)"
    
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.Cols = 28
    GridOAProd.Rows = 4
    GridOAProd.FixedRows = 3
    GridOAProd.Col = 0
    GridOAProd.Row = 0
    GridOAProd.CellFontBold = True
    GridOAProd.CellFontSize = 11
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontName = "Tahoma"
    GridOAProd.CellFontUnderline = True
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridDots
    
    GridOAProd.Width = frmmain.Width - 600
        
   ' Dim i As Integer
    
    
    For i = 1 To 3
        GridOAProd.Col = i
        GridOAProd.Row = 1
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 9
    Next
    
    GridOAProd.TextMatrix(1, 1) = "Previous Year"
    GridOAProd.TextMatrix(1, 2) = "Previous Year"
    GridOAProd.TextMatrix(1, 3) = "Previous Year"
    GridOAProd.TextMatrix(1, 4) = "Previous Year"
    GridOAProd.TextMatrix(1, 5) = "Previous Year"
    GridOAProd.TextMatrix(1, 6) = "Previous Year"
    GridOAProd.TextMatrix(1, 7) = "Previous Year"
    GridOAProd.TextMatrix(1, 8) = "Previous Year"
    GridOAProd.TextMatrix(1, 9) = "Previous Year"
    GridOAProd.TextMatrix(1, 10) = "Previous Year"
    GridOAProd.TextMatrix(1, 11) = "Previous Year"
    GridOAProd.TextMatrix(1, 12) = "Previous Year"
    GridOAProd.TextMatrix(1, 13) = "Previous Year"
    GridOAProd.TextMatrix(1, 14) = "Previous Year"
    GridOAProd.TextMatrix(1, 15) = "Previous Year"
    GridOAProd.TextMatrix(1, 16) = "Previous Year"
    GridOAProd.TextMatrix(1, 17) = "Previous Year"
    GridOAProd.TextMatrix(1, 18) = "Previous Year"
    GridOAProd.TextMatrix(1, 19) = "Previous Year"
    GridOAProd.TextMatrix(1, 20) = "Previous Year"
    GridOAProd.TextMatrix(1, 21) = "Previous Year"
    GridOAProd.TextMatrix(1, 22) = "Previous Year"
    GridOAProd.TextMatrix(1, 23) = "Previous Year"
    GridOAProd.TextMatrix(1, 24) = "Previous Year"
    GridOAProd.TextMatrix(1, 25) = "Previous Year"
    GridOAProd.TextMatrix(1, 26) = "Previous Year"
    GridOAProd.TextMatrix(1, 27) = "Previous Year"
    GridOAProd.Col = 2
    GridOAProd.Row = 1
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(1) = True
    
    
    
    GridOAProd.TextMatrix(2, 2) = "Total"
    GridOAProd.TextMatrix(2, 3) = "Total"
    
    GridOAProd.Col = 2
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(2) = True
    
    GridOAProd.TextMatrix(3, 2) = "Qty"
    GridOAProd.TextMatrix(3, 3) = "Value"
    
    
    GridOAProd.TextMatrix(2, 4) = "April"
    GridOAProd.TextMatrix(2, 5) = "April"
    
    GridOAProd.Col = 4
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(2) = True
    
    GridOAProd.TextMatrix(3, 4) = "Qty"
    GridOAProd.TextMatrix(3, 5) = "Value"
    
    
    GridOAProd.TextMatrix(2, 6) = "May"
    GridOAProd.TextMatrix(2, 7) = "May"
    
    GridOAProd.Col = 6
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 8) = "June"
    GridOAProd.TextMatrix(2, 9) = "June"
    
    GridOAProd.Col = 8
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 10) = "July"
    GridOAProd.TextMatrix(2, 11) = "July"
    
    GridOAProd.Col = 10
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 12) = "August"
    GridOAProd.TextMatrix(2, 13) = "August"
    
    GridOAProd.Col = 12
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 14) = "September"
    GridOAProd.TextMatrix(2, 15) = "September"
    
    GridOAProd.Col = 14
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 16) = "October"
    GridOAProd.TextMatrix(2, 17) = "October"
    
    GridOAProd.Col = 16
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 18) = "November"
    GridOAProd.TextMatrix(2, 19) = "November"
    
    GridOAProd.Col = 18
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 20) = "December"
    GridOAProd.TextMatrix(2, 21) = "December"
    
    GridOAProd.Col = 20
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 22) = "January"
    GridOAProd.TextMatrix(2, 23) = "January"
    
    GridOAProd.Col = 22
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 24) = "February"
    GridOAProd.TextMatrix(2, 25) = "February"
    
    GridOAProd.Col = 24
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 26) = "March"
    GridOAProd.TextMatrix(2, 27) = "March"
    
    GridOAProd.Col = 26
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    
    
    GridOAProd.TextMatrix(3, 6) = "Qty"
    GridOAProd.TextMatrix(3, 7) = "Value"
    GridOAProd.TextMatrix(3, 8) = "Qty"
    GridOAProd.TextMatrix(3, 9) = "Value"
    GridOAProd.TextMatrix(3, 10) = "Qty"
    GridOAProd.TextMatrix(3, 11) = "Value"
    GridOAProd.TextMatrix(3, 12) = "Qty"
    GridOAProd.TextMatrix(3, 13) = "Value"
    GridOAProd.TextMatrix(3, 14) = "Qty"
    GridOAProd.TextMatrix(3, 15) = "Value"
    GridOAProd.TextMatrix(3, 16) = "Qty"
    GridOAProd.TextMatrix(3, 17) = "Value"
    GridOAProd.TextMatrix(3, 18) = "Qty"
    GridOAProd.TextMatrix(3, 19) = "Value"
    GridOAProd.TextMatrix(3, 20) = "Qty"
    GridOAProd.TextMatrix(3, 21) = "Value"
    GridOAProd.TextMatrix(3, 22) = "Qty"
    GridOAProd.TextMatrix(3, 23) = "Value"
    GridOAProd.TextMatrix(3, 24) = "Qty"
    GridOAProd.TextMatrix(3, 25) = "Value"
    GridOAProd.TextMatrix(3, 26) = "Qty"
    GridOAProd.TextMatrix(3, 27) = "Value"
    
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 2
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 8
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellBackColor = &HFFFFC0
    Next
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 3
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 8
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellBackColor = &HFFFFC0
    Next
    GridOAProd.Rows = GridOAProd.Rows + 1
    GridOAProd.Col = 0
    GridOAProd.Row = 3
    GridOAProd.CellFontBold = True
    GridOAProd.CellFontSize = 10
    GridOAProd.CellForeColor = vbBlack
   
    GridOAProd.FixedRows = 2
    GridOAProd.GridLinesFixed = flexGridNone
     
    GridOAProd.Rows = 6
    GridOAProd.TextMatrix(4, 1) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 2) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 3) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 4) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 5) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 6) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 7) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 8) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 9) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 10) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 11) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 12) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 13) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 14) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 15) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 16) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 17) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 18) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 19) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 20) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 21) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 22) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 23) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 24) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 25) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 26) = "EXPOERT & DOMESTIC"
    GridOAProd.TextMatrix(4, 27) = "EXPOERT & DOMESTIC"
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(4) = True
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.Row = 4
        GridOAProd.Col = n
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellFontBold = True
        GridOAProd.CellBackColor = vbGreen
        GridOAProd.CellAlignment = flexAlignCenterTop
    Next
    GridOAProd.Rows = 6
    i = 5
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = "Total"
            GridOAProd.Col = 1
            GridOAProd.Row = i
            GridOAProd.CellFontBold = True
                GridOAProd.CellBackColor = &HC0C0C0
            
            For n = 2 To GridOAProd.Cols - 1
            If IsNull(mRs.Fields(n - 1)) = True Then
                GridOAProd.TextMatrix(i, n) = 0
            Else
                GridOAProd.TextMatrix(i, n) = mRs.Fields(n - 1)
            End If
                GridOAProd.Col = n
                GridOAProd.Row = i
                GridOAProd.CellFontBold = True
                GridOAProd.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
      mStr = " Select Case When Code like 'SSFC%' Then 'Flanges' Else Code End as Code ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'   Then abs(taxable) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Branch ='HO' And Type in ('SAL','EXS') And code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSWET','SSSET','SSWT')  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '" + mYearCode + "'   And Type in ('SAL','EXS') And TotQty<>0) group By Code Order By code "
    
    GridOAProd.Rows = GridOAProd.Rows + 6
    GridOAProd.TextMatrix(i, 1) = "SSPS"
            GridOAProd.TextMatrix(i + 1, 1) = "SSTS & SSUS"
            GridOAProd.TextMatrix(i + 2, 1) = "SSBS"
            GridOAProd.TextMatrix(i + 3, 1) = "E.P.SEAMLESS"
            GridOAProd.TextMatrix(i + 4, 1) = "E.P.WELDED"
            GridOAProd.TextMatrix(i + 5, 1) = "WELDED"
            GridOAProd.TextMatrix(i + 6, 1) = "FLANGES"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
        If mRs.Fields(0) = "SSPS" Then
            GridOAProd.TextMatrix(i, 2) = Val(GridOAProd.TextMatrix(i, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i, 3) = Val(GridOAProd.TextMatrix(i, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i, 4) = Val(GridOAProd.TextMatrix(i, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i, 5) = Val(GridOAProd.TextMatrix(i, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i, 6) = Val(GridOAProd.TextMatrix(i, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i, 7) = Val(GridOAProd.TextMatrix(i, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i, 8) = Val(GridOAProd.TextMatrix(i, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i, 9) = Val(GridOAProd.TextMatrix(i, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i, 10) = Val(GridOAProd.TextMatrix(i, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i, 11) = Val(GridOAProd.TextMatrix(i, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i, 12) = Val(GridOAProd.TextMatrix(i, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i, 13) = Val(GridOAProd.TextMatrix(i, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i, 14) = Val(GridOAProd.TextMatrix(i, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i, 15) = Val(GridOAProd.TextMatrix(i, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i, 16) = Val(GridOAProd.TextMatrix(i, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i, 17) = Val(GridOAProd.TextMatrix(i, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i, 18) = Val(GridOAProd.TextMatrix(i, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i, 19) = Val(GridOAProd.TextMatrix(i, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i, 20) = Val(GridOAProd.TextMatrix(i, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i, 21) = Val(GridOAProd.TextMatrix(i, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i, 22) = Val(GridOAProd.TextMatrix(i, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i, 23) = Val(GridOAProd.TextMatrix(i, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i, 24) = Val(GridOAProd.TextMatrix(i, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i, 25) = Val(GridOAProd.TextMatrix(i, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i, 26) = Val(GridOAProd.TextMatrix(i, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i, 27) = Val(GridOAProd.TextMatrix(i, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
            GridOAProd.TextMatrix(i + 1, 2) = Val(GridOAProd.TextMatrix(i + 1, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 1, 3) = Val(GridOAProd.TextMatrix(i + 1, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 1, 4) = Val(GridOAProd.TextMatrix(i + 1, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 1, 5) = Val(GridOAProd.TextMatrix(i + 1, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 1, 6) = Val(GridOAProd.TextMatrix(i + 1, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 1, 7) = Val(GridOAProd.TextMatrix(i + 1, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 1, 8) = Val(GridOAProd.TextMatrix(i + 1, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 1, 9) = Val(GridOAProd.TextMatrix(i + 1, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 1, 10) = Val(GridOAProd.TextMatrix(i + 1, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 1, 11) = Val(GridOAProd.TextMatrix(i + 1, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 1, 12) = Val(GridOAProd.TextMatrix(i + 1, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 1, 13) = Val(GridOAProd.TextMatrix(i + 1, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 1, 14) = Val(GridOAProd.TextMatrix(i + 1, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 1, 15) = Val(GridOAProd.TextMatrix(i + 1, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 1, 16) = Val(GridOAProd.TextMatrix(i + 1, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 1, 17) = Val(GridOAProd.TextMatrix(i + 1, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 1, 18) = Val(GridOAProd.TextMatrix(i + 1, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 1, 19) = Val(GridOAProd.TextMatrix(i + 1, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 1, 20) = Val(GridOAProd.TextMatrix(i + 1, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 1, 21) = Val(GridOAProd.TextMatrix(i + 1, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 1, 22) = Val(GridOAProd.TextMatrix(i + 1, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 1, 23) = Val(GridOAProd.TextMatrix(i + 1, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 1, 24) = Val(GridOAProd.TextMatrix(i + 1, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 1, 25) = Val(GridOAProd.TextMatrix(i + 1, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 1, 26) = Val(GridOAProd.TextMatrix(i + 1, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 1, 27) = Val(GridOAProd.TextMatrix(i + 1, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSBS" Then
            GridOAProd.TextMatrix(i + 2, 2) = Val(GridOAProd.TextMatrix(i + 2, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 2, 3) = Val(GridOAProd.TextMatrix(i + 2, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 2, 4) = Val(GridOAProd.TextMatrix(i + 2, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 2, 5) = Val(GridOAProd.TextMatrix(i + 2, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 2, 6) = Val(GridOAProd.TextMatrix(i + 2, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 2, 7) = Val(GridOAProd.TextMatrix(i + 2, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 2, 8) = Val(GridOAProd.TextMatrix(i + 2, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 2, 9) = Val(GridOAProd.TextMatrix(i + 2, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 2, 10) = Val(GridOAProd.TextMatrix(i + 2, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 2, 11) = Val(GridOAProd.TextMatrix(i + 2, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 2, 12) = Val(GridOAProd.TextMatrix(i + 2, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 2, 13) = Val(GridOAProd.TextMatrix(i + 2, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 2, 14) = Val(GridOAProd.TextMatrix(i + 2, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 2, 15) = Val(GridOAProd.TextMatrix(i + 2, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 2, 16) = Val(GridOAProd.TextMatrix(i + 2, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 2, 17) = Val(GridOAProd.TextMatrix(i + 2, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 2, 18) = Val(GridOAProd.TextMatrix(i + 2, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 2, 19) = Val(GridOAProd.TextMatrix(i + 2, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 2, 20) = Val(GridOAProd.TextMatrix(i + 2, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 2, 21) = Val(GridOAProd.TextMatrix(i + 2, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 2, 22) = Val(GridOAProd.TextMatrix(i + 2, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 2, 23) = Val(GridOAProd.TextMatrix(i + 2, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 2, 24) = Val(GridOAProd.TextMatrix(i + 2, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 2, 25) = Val(GridOAProd.TextMatrix(i + 2, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 2, 26) = Val(GridOAProd.TextMatrix(i + 2, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 2, 27) = Val(GridOAProd.TextMatrix(i + 2, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSEST" Or mRs.Fields(0) = "SSSET" Then
            GridOAProd.TextMatrix(i + 3, 2) = Val(GridOAProd.TextMatrix(i + 3, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 3, 3) = Val(GridOAProd.TextMatrix(i + 3, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 3, 4) = Val(GridOAProd.TextMatrix(i + 3, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 3, 5) = Val(GridOAProd.TextMatrix(i + 3, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 3, 6) = Val(GridOAProd.TextMatrix(i + 3, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 3, 7) = Val(GridOAProd.TextMatrix(i + 3, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 3, 8) = Val(GridOAProd.TextMatrix(i + 3, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 3, 9) = Val(GridOAProd.TextMatrix(i + 3, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 3, 10) = Val(GridOAProd.TextMatrix(i + 3, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 3, 11) = Val(GridOAProd.TextMatrix(i + 3, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 3, 12) = Val(GridOAProd.TextMatrix(i + 3, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 3, 13) = Val(GridOAProd.TextMatrix(i + 3, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 3, 14) = Val(GridOAProd.TextMatrix(i + 3, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 3, 15) = Val(GridOAProd.TextMatrix(i + 3, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 3, 16) = Val(GridOAProd.TextMatrix(i + 3, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 3, 17) = Val(GridOAProd.TextMatrix(i + 3, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 3, 18) = Val(GridOAProd.TextMatrix(i + 3, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 3, 19) = Val(GridOAProd.TextMatrix(i + 3, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 3, 20) = Val(GridOAProd.TextMatrix(i + 3, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 3, 21) = Val(GridOAProd.TextMatrix(i + 3, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 3, 22) = Val(GridOAProd.TextMatrix(i + 3, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 3, 23) = Val(GridOAProd.TextMatrix(i + 3, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 3, 24) = Val(GridOAProd.TextMatrix(i + 3, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 3, 25) = Val(GridOAProd.TextMatrix(i + 3, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 3, 26) = Val(GridOAProd.TextMatrix(i + 3, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 3, 27) = Val(GridOAProd.TextMatrix(i + 3, 27)) + mRs.Fields(26)
            
         ElseIf mRs.Fields(0) = "SSWET" Then
            
            GridOAProd.TextMatrix(i + 4, 2) = Val(GridOAProd.TextMatrix(i + 4, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 4, 3) = Val(GridOAProd.TextMatrix(i + 4, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 4, 4) = Val(GridOAProd.TextMatrix(i + 4, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 4, 5) = Val(GridOAProd.TextMatrix(i + 4, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 4, 6) = Val(GridOAProd.TextMatrix(i + 4, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 4, 7) = Val(GridOAProd.TextMatrix(i + 4, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 4, 8) = Val(GridOAProd.TextMatrix(i + 4, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 4, 9) = Val(GridOAProd.TextMatrix(i + 4, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 4, 10) = Val(GridOAProd.TextMatrix(i + 4, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 4, 11) = Val(GridOAProd.TextMatrix(i + 4, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 4, 12) = Val(GridOAProd.TextMatrix(i + 4, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 4, 13) = Val(GridOAProd.TextMatrix(i + 4, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 4, 14) = Val(GridOAProd.TextMatrix(i + 4, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 4, 15) = Val(GridOAProd.TextMatrix(i + 4, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 4, 16) = Val(GridOAProd.TextMatrix(i + 4, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 4, 17) = Val(GridOAProd.TextMatrix(i + 4, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 4, 18) = Val(GridOAProd.TextMatrix(i + 4, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 4, 19) = Val(GridOAProd.TextMatrix(i + 4, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 4, 20) = Val(GridOAProd.TextMatrix(i + 4, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 4, 21) = Val(GridOAProd.TextMatrix(i + 4, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 4, 22) = Val(GridOAProd.TextMatrix(i + 4, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 4, 23) = Val(GridOAProd.TextMatrix(i + 4, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 4, 24) = Val(GridOAProd.TextMatrix(i + 4, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 4, 25) = Val(GridOAProd.TextMatrix(i + 4, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 4, 26) = Val(GridOAProd.TextMatrix(i + 4, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 4, 27) = Val(GridOAProd.TextMatrix(i + 4, 27)) + mRs.Fields(26)
        ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Or mRs.Fields(0) = "SSWST" Then
            
            GridOAProd.TextMatrix(i + 5, 2) = Val(GridOAProd.TextMatrix(i + 5, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 5, 3) = Val(GridOAProd.TextMatrix(i + 5, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 5, 4) = Val(GridOAProd.TextMatrix(i + 5, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 5, 5) = Val(GridOAProd.TextMatrix(i + 5, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 5, 6) = Val(GridOAProd.TextMatrix(i + 5, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 5, 7) = Val(GridOAProd.TextMatrix(i + 5, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 5, 8) = Val(GridOAProd.TextMatrix(i + 5, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 5, 9) = Val(GridOAProd.TextMatrix(i + 5, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 5, 10) = Val(GridOAProd.TextMatrix(i + 5, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 5, 11) = Val(GridOAProd.TextMatrix(i + 5, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 5, 12) = Val(GridOAProd.TextMatrix(i + 5, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 5, 13) = Val(GridOAProd.TextMatrix(i + 5, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 5, 14) = Val(GridOAProd.TextMatrix(i + 5, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 5, 15) = Val(GridOAProd.TextMatrix(i + 5, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 5, 16) = Val(GridOAProd.TextMatrix(i + 5, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 5, 17) = Val(GridOAProd.TextMatrix(i + 5, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 5, 18) = Val(GridOAProd.TextMatrix(i + 5, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 5, 19) = Val(GridOAProd.TextMatrix(i + 5, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 5, 20) = Val(GridOAProd.TextMatrix(i + 5, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 5, 21) = Val(GridOAProd.TextMatrix(i + 5, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 5, 22) = Val(GridOAProd.TextMatrix(i + 5, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 5, 23) = Val(GridOAProd.TextMatrix(i + 5, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 5, 24) = Val(GridOAProd.TextMatrix(i + 5, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 5, 25) = Val(GridOAProd.TextMatrix(i + 5, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 5, 26) = Val(GridOAProd.TextMatrix(i + 5, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 5, 27) = Val(GridOAProd.TextMatrix(i + 5, 27)) + mRs.Fields(26)
        ElseIf mRs.Fields(0) = "Flanges" Then
            GridOAProd.TextMatrix(i + 6, 2) = Val(GridOAProd.TextMatrix(i + 6, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 6, 3) = Val(GridOAProd.TextMatrix(i + 6, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 6, 4) = Val(GridOAProd.TextMatrix(i + 6, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 6, 5) = Val(GridOAProd.TextMatrix(i + 6, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 6, 6) = Val(GridOAProd.TextMatrix(i + 6, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 6, 7) = Val(GridOAProd.TextMatrix(i + 6, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 6, 8) = Val(GridOAProd.TextMatrix(i + 6, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 6, 9) = Val(GridOAProd.TextMatrix(i + 6, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 6, 10) = Val(GridOAProd.TextMatrix(i + 6, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 6, 11) = Val(GridOAProd.TextMatrix(i + 6, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 6, 12) = Val(GridOAProd.TextMatrix(i + 6, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 6, 13) = Val(GridOAProd.TextMatrix(i + 6, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 6, 14) = Val(GridOAProd.TextMatrix(i + 6, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 6, 15) = Val(GridOAProd.TextMatrix(i + 6, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 6, 16) = Val(GridOAProd.TextMatrix(i + 6, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 6, 17) = Val(GridOAProd.TextMatrix(i + 6, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 6, 18) = Val(GridOAProd.TextMatrix(i + 6, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 6, 19) = Val(GridOAProd.TextMatrix(i + 6, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 6, 20) = Val(GridOAProd.TextMatrix(i + 6, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 6, 21) = Val(GridOAProd.TextMatrix(i + 6, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 6, 22) = Val(GridOAProd.TextMatrix(i + 6, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 6, 23) = Val(GridOAProd.TextMatrix(i + 6, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 6, 24) = Val(GridOAProd.TextMatrix(i + 6, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 6, 25) = Val(GridOAProd.TextMatrix(i + 6, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 6, 26) = Val(GridOAProd.TextMatrix(i + 6, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 6, 27) = Val(GridOAProd.TextMatrix(i + 6, 27)) + mRs.Fields(26)
         End If
                     mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
   ' i = i + 5
   
    
   
    'Previous year sales fittings
    GridOAProd.Rows = GridOAProd.Rows + 1
    i = GridOAProd.Rows - 1
      mStr = " Select 'Fittings' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'   Then abs(taxable) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Branch ='HO' And Type in ('SAL','EXS') And code in (Select Code From Itemmaster I Where grp  in ('100573'))  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '" + mYearCode + "'   And Type in ('SAL','EXS') And TotQty<>0)  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = mRs.Fields(0)
            GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
            GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
            GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
            GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
            GridOAProd.TextMatrix(i, 6) = mRs.Fields(5)
            GridOAProd.TextMatrix(i, 7) = mRs.Fields(6)
            GridOAProd.TextMatrix(i, 8) = mRs.Fields(7)
            GridOAProd.TextMatrix(i, 9) = mRs.Fields(8)
            GridOAProd.TextMatrix(i, 10) = mRs.Fields(9)
            GridOAProd.TextMatrix(i, 11) = mRs.Fields(10)
            GridOAProd.TextMatrix(i, 12) = mRs.Fields(11)
            GridOAProd.TextMatrix(i, 13) = mRs.Fields(12)
            GridOAProd.TextMatrix(i, 14) = mRs.Fields(13)
            GridOAProd.TextMatrix(i, 15) = mRs.Fields(14)
            GridOAProd.TextMatrix(i, 16) = mRs.Fields(15)
            GridOAProd.TextMatrix(i, 17) = mRs.Fields(16)
            GridOAProd.TextMatrix(i, 18) = mRs.Fields(17)
            GridOAProd.TextMatrix(i, 19) = mRs.Fields(18)
            GridOAProd.TextMatrix(i, 20) = mRs.Fields(19)
            GridOAProd.TextMatrix(i, 21) = mRs.Fields(20)
            GridOAProd.TextMatrix(i, 22) = mRs.Fields(21)
            GridOAProd.TextMatrix(i, 23) = mRs.Fields(22)
            GridOAProd.TextMatrix(i, 24) = mRs.Fields(23)
            GridOAProd.TextMatrix(i, 25) = mRs.Fields(24)
            GridOAProd.TextMatrix(i, 26) = mRs.Fields(25)
            GridOAProd.TextMatrix(i, 27) = mRs.Fields(26)
            i = i + 1
            GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
     Else
            GridOAProd.TextMatrix(i, 1) = "Fittings"
     
    End If
    mRs.Close
    
    
    For i = 1 To GridOAProd.Rows - 1
        For n = 1 To GridOAProd.Cols - 1
            GridOAProd.ColWidth(n) = 1200
            If i > 5 Then
            GridOAProd.Row = i
            GridOAProd.Col = n
            GridOAProd.CellBackColor = vbWhite
            End If
        Next
    Next
    
    'GridOAProd.Rows = GridOAProd.Rows - 1
    Gridsales.Top = 0
    Gridsales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    Grid.ColWidth(0) = 0
    Gridsales.ScrollBars = flexScrollBarBoth
    Grid.ScrollBars = flexScrollBarBoth
    GridOAProd.ScrollBars = flexScrollBarBoth
    Gridsales.Left = CmdOABook.Width + 500
    GridOA.Visible = False
    Gridsales.Height = Gridsales.Rows * 450
    GridOAProd.Top = Gridsales.Height - 500
    GridOAProd.Height = GridOA.Rows * 450
    'Gridsales.Rows = Gridsales.Rows - 1
    GridOAProd.Left = Gridsales.Left
    Grid.Left = GridOAProd.Left
    GridOAProd.Visible = True
    Gridsales.Visible = True
    GridOAProd.Top = Gridsales.Height
    'GridOAProd.Top = 0
    'Grid.Visible = True
    'Grid.Width = GridSales.Width
    'Grid.Left = GridSales.Left
    'Grid.Top = GridSales.Height + GridOAProd.Height + 500
    Grid.Visible = False
    GridOAProd.Height = GridOAProd.Rows * 500
    GridOAProd.Width = Gridsales.Width
    GridOAProd.Left = 100
    GridOAProd.Left = Gridsales.Left
    'GridOAProd.Rows = GridOAProd.Rows - 1
    'Gridsales.Rows = Gridsales.Rows - 1
    Gridsales.Width = Gridsales.Width - 1000
    GridOAProd.Width = Gridsales.Width
    
    GridOAProd.FixedCols = 4
    Gridsales.FixedCols = 4
    GridOAProd.GridLinesFixed = flexGridInset
    Gridsales.GridLinesFixed = flexGridInset
    
    GridOAProd.FixedRows = 2
    Gridsales.FixedRows = 2
    Gridsales.BorderStyle = flexBorderSingle
    GridOAProd.BorderStyle = flexBorderSingle
   
    For z = 4 To Gridsales.Cols - 1
        Gridsales.TextMatrix(1, z) = " "
    Next
    Gridsales.MergeRow(4) = True
    For z = 4 To GridOAProd.Cols - 1
        GridOAProd.TextMatrix(1, z) = " "
    Next
    GridOAProd.MergeRow(4) = True
    
    For z = 1 To Gridsales.Cols - 1
        Gridsales.TextMatrix(0, z) = " "
    Next
    Gridsales.MergeRow(0) = True
    For z = 1 To GridOAProd.Cols - 1
        GridOAProd.TextMatrix(0, z) = " "
    Next
    GridOAProd.MergeRow(0) = True
    
  
End Function
Private Function getMonthlySalesExp()
    'previous sales
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim mOatype As String

    mYearCode = GetYearCodeOld(Now)
    mStr = " Select 'TOTAL' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'   Then abs(taxable) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Branch ='HO' And Type in ('EXS')  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '" + mYearCode + "' And Type in ('EXS') And TotQty<>0)"
    
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.Cols = 28
    GridOAProd.Rows = 4
    GridOAProd.FixedRows = 3
    GridOAProd.Col = 0
    GridOAProd.Row = 0
    GridOAProd.CellFontBold = True
    GridOAProd.CellFontSize = 11
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontName = "Tahoma"
    GridOAProd.CellFontUnderline = True
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridDots
    
    GridOAProd.Width = frmmain.Width - 600
        
   ' Dim i As Integer
    
    
    For i = 1 To 3
        GridOAProd.Col = i
        GridOAProd.Row = 1
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 9
    Next
    
    GridOAProd.TextMatrix(1, 1) = "Previous Year"
    GridOAProd.TextMatrix(1, 2) = "Previous Year"
    GridOAProd.TextMatrix(1, 3) = "Previous Year"
    GridOAProd.TextMatrix(1, 4) = "Previous Year"
    GridOAProd.TextMatrix(1, 5) = "Previous Year"
    GridOAProd.TextMatrix(1, 6) = "Previous Year"
    GridOAProd.TextMatrix(1, 7) = "Previous Year"
    GridOAProd.TextMatrix(1, 8) = "Previous Year"
    GridOAProd.TextMatrix(1, 9) = "Previous Year"
    GridOAProd.TextMatrix(1, 10) = "Previous Year"
    GridOAProd.TextMatrix(1, 11) = "Previous Year"
    GridOAProd.TextMatrix(1, 12) = "Previous Year"
    GridOAProd.TextMatrix(1, 13) = "Previous Year"
    GridOAProd.TextMatrix(1, 14) = "Previous Year"
    GridOAProd.TextMatrix(1, 15) = "Previous Year"
    GridOAProd.TextMatrix(1, 16) = "Previous Year"
    GridOAProd.TextMatrix(1, 17) = "Previous Year"
    GridOAProd.TextMatrix(1, 18) = "Previous Year"
    GridOAProd.TextMatrix(1, 19) = "Previous Year"
    GridOAProd.TextMatrix(1, 20) = "Previous Year"
    GridOAProd.TextMatrix(1, 21) = "Previous Year"
    GridOAProd.TextMatrix(1, 22) = "Previous Year"
    GridOAProd.TextMatrix(1, 23) = "Previous Year"
    GridOAProd.TextMatrix(1, 24) = "Previous Year"
    GridOAProd.TextMatrix(1, 25) = "Previous Year"
    GridOAProd.TextMatrix(1, 26) = "Previous Year"
    GridOAProd.TextMatrix(1, 27) = "Previous Year"
    GridOAProd.Col = 2
    GridOAProd.Row = 1
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(1) = True
    
    
    
    GridOAProd.TextMatrix(2, 2) = "Total"
    GridOAProd.TextMatrix(2, 3) = "Total"
    
    GridOAProd.Col = 2
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(2) = True
    
    GridOAProd.TextMatrix(3, 2) = "Qty"
    GridOAProd.TextMatrix(3, 3) = "Value"
    
    
    GridOAProd.TextMatrix(2, 4) = "April"
    GridOAProd.TextMatrix(2, 5) = "April"
    
    GridOAProd.Col = 4
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(2) = True
    
    GridOAProd.TextMatrix(3, 4) = "Qty"
    GridOAProd.TextMatrix(3, 5) = "Value"
    
    
    GridOAProd.TextMatrix(2, 6) = "May"
    GridOAProd.TextMatrix(2, 7) = "May"
    
    GridOAProd.Col = 6
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 8) = "June"
    GridOAProd.TextMatrix(2, 9) = "June"
    
    GridOAProd.Col = 8
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 10) = "July"
    GridOAProd.TextMatrix(2, 11) = "July"
    
    GridOAProd.Col = 10
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 12) = "August"
    GridOAProd.TextMatrix(2, 13) = "August"
    
    GridOAProd.Col = 12
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 14) = "September"
    GridOAProd.TextMatrix(2, 15) = "September"
    
    GridOAProd.Col = 14
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 16) = "October"
    GridOAProd.TextMatrix(2, 17) = "October"
    
    GridOAProd.Col = 16
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 18) = "November"
    GridOAProd.TextMatrix(2, 19) = "November"
    
    GridOAProd.Col = 18
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 20) = "December"
    GridOAProd.TextMatrix(2, 21) = "December"
    
    GridOAProd.Col = 20
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 22) = "January"
    GridOAProd.TextMatrix(2, 23) = "January"
    
    GridOAProd.Col = 22
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 24) = "February"
    GridOAProd.TextMatrix(2, 25) = "February"
    
    GridOAProd.Col = 24
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 26) = "March"
    GridOAProd.TextMatrix(2, 27) = "March"
    
    GridOAProd.Col = 26
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    
    
    GridOAProd.TextMatrix(3, 6) = "Qty"
    GridOAProd.TextMatrix(3, 7) = "Value"
    GridOAProd.TextMatrix(3, 8) = "Qty"
    GridOAProd.TextMatrix(3, 9) = "Value"
    GridOAProd.TextMatrix(3, 10) = "Qty"
    GridOAProd.TextMatrix(3, 11) = "Value"
    GridOAProd.TextMatrix(3, 12) = "Qty"
    GridOAProd.TextMatrix(3, 13) = "Value"
    GridOAProd.TextMatrix(3, 14) = "Qty"
    GridOAProd.TextMatrix(3, 15) = "Value"
    GridOAProd.TextMatrix(3, 16) = "Qty"
    GridOAProd.TextMatrix(3, 17) = "Value"
    GridOAProd.TextMatrix(3, 18) = "Qty"
    GridOAProd.TextMatrix(3, 19) = "Value"
    GridOAProd.TextMatrix(3, 20) = "Qty"
    GridOAProd.TextMatrix(3, 21) = "Value"
    GridOAProd.TextMatrix(3, 22) = "Qty"
    GridOAProd.TextMatrix(3, 23) = "Value"
    GridOAProd.TextMatrix(3, 24) = "Qty"
    GridOAProd.TextMatrix(3, 25) = "Value"
    GridOAProd.TextMatrix(3, 26) = "Qty"
    GridOAProd.TextMatrix(3, 27) = "Value"
    
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 2
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 8
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellBackColor = &HFFFFC0
    Next
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 3
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 8
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellBackColor = &HFFFFC0
    Next
    GridOAProd.Rows = GridOAProd.Rows + 1
    GridOAProd.Col = 0
    GridOAProd.Row = 3
    GridOAProd.CellFontBold = True
    GridOAProd.CellFontSize = 10
    GridOAProd.CellForeColor = vbBlack
   
    GridOAProd.FixedRows = 2
    GridOAProd.GridLinesFixed = flexGridNone
     
    GridOAProd.Rows = 6
    
    GridOAProd.TextMatrix(4, 1) = "EXPORT"
    GridOAProd.TextMatrix(4, 2) = "EXPORT"
    GridOAProd.TextMatrix(4, 3) = "EXPORT"
    GridOAProd.TextMatrix(4, 4) = "EXPORT"
    GridOAProd.TextMatrix(4, 5) = "EXPORT"
    GridOAProd.TextMatrix(4, 6) = "EXPORT"
    GridOAProd.TextMatrix(4, 7) = "EXPORT"
    GridOAProd.TextMatrix(4, 8) = "EXPORT"
    GridOAProd.TextMatrix(4, 9) = "EXPORT"
    GridOAProd.TextMatrix(4, 10) = "EXPORT"
    GridOAProd.TextMatrix(4, 11) = "EXPORT"
    GridOAProd.TextMatrix(4, 12) = "EXPORT"
    GridOAProd.TextMatrix(4, 13) = "EXPORT"
    GridOAProd.TextMatrix(4, 14) = "EXPORT"
    GridOAProd.TextMatrix(4, 15) = "EXPORT"
    GridOAProd.TextMatrix(4, 16) = "EXPORT"
    GridOAProd.TextMatrix(4, 17) = "EXPORT"
    GridOAProd.TextMatrix(4, 18) = "EXPORT"
    GridOAProd.TextMatrix(4, 19) = "EXPORT"
    GridOAProd.TextMatrix(4, 20) = "EXPORT"
    GridOAProd.TextMatrix(4, 21) = "EXPORT"
    GridOAProd.TextMatrix(4, 22) = "EXPORT"
    GridOAProd.TextMatrix(4, 23) = "EXPORT"
    GridOAProd.TextMatrix(4, 24) = "EXPORT"
    GridOAProd.TextMatrix(4, 25) = "EXPORT"
    GridOAProd.TextMatrix(4, 26) = "EXPORT"
    GridOAProd.TextMatrix(4, 27) = "EXPORT"
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(4) = True
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.Row = 4
        GridOAProd.Col = n
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellFontBold = True
        GridOAProd.CellBackColor = vbGreen
        GridOAProd.CellAlignment = flexAlignCenterTop
    Next
    GridOAProd.Rows = 6
    i = 5
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = "Total"
            GridOAProd.Col = 1
            GridOAProd.Row = i
            GridOAProd.CellFontBold = True
                GridOAProd.CellBackColor = &HC0C0C0
            
            For n = 2 To GridOAProd.Cols - 1
            If IsNull(mRs.Fields(n - 1)) = True Then
                GridOAProd.TextMatrix(i, n) = 0
            Else
                GridOAProd.TextMatrix(i, n) = mRs.Fields(n - 1)
            End If
                GridOAProd.Col = n
                GridOAProd.Row = i
                GridOAProd.CellFontBold = True
                GridOAProd.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
      mStr = " Select Code ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'   Then abs(taxable) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Branch ='HO' And Type in ('EXS') And code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '" + mYearCode + "'   And Type in ('EXS') And TotQty<>0) group By Code Order By code "
    
    GridOAProd.Rows = GridOAProd.Rows + 4
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
        If mRs.Fields(0) = "SSPS" Then
                GridOAProd.TextMatrix(i, 1) = "SSPS"
                GridOAProd.TextMatrix(i, 2) = Val(GridOAProd.TextMatrix(i, 2)) + mRs.Fields(1)
                GridOAProd.TextMatrix(i, 3) = Val(GridOAProd.TextMatrix(i, 3)) + mRs.Fields(2)
                GridOAProd.TextMatrix(i, 4) = Val(GridOAProd.TextMatrix(i, 4)) + mRs.Fields(3)
                GridOAProd.TextMatrix(i, 5) = Val(GridOAProd.TextMatrix(i, 5)) + mRs.Fields(4)
                GridOAProd.TextMatrix(i, 6) = Val(GridOAProd.TextMatrix(i, 6)) + mRs.Fields(5)
                GridOAProd.TextMatrix(i, 7) = Val(GridOAProd.TextMatrix(i, 7)) + mRs.Fields(6)
                GridOAProd.TextMatrix(i, 8) = Val(GridOAProd.TextMatrix(i, 8)) + mRs.Fields(7)
                GridOAProd.TextMatrix(i, 9) = Val(GridOAProd.TextMatrix(i, 9)) + mRs.Fields(8)
                GridOAProd.TextMatrix(i, 10) = Val(GridOAProd.TextMatrix(i, 10)) + mRs.Fields(9)
                GridOAProd.TextMatrix(i, 11) = Val(GridOAProd.TextMatrix(i, 11)) + mRs.Fields(10)
                GridOAProd.TextMatrix(i, 12) = Val(GridOAProd.TextMatrix(i, 12)) + mRs.Fields(11)
                GridOAProd.TextMatrix(i, 13) = Val(GridOAProd.TextMatrix(i, 13)) + mRs.Fields(12)
                GridOAProd.TextMatrix(i, 14) = Val(GridOAProd.TextMatrix(i, 14)) + mRs.Fields(13)
                GridOAProd.TextMatrix(i, 15) = Val(GridOAProd.TextMatrix(i, 15)) + mRs.Fields(14)
                GridOAProd.TextMatrix(i, 16) = Val(GridOAProd.TextMatrix(i, 16)) + mRs.Fields(15)
                GridOAProd.TextMatrix(i, 17) = Val(GridOAProd.TextMatrix(i, 17)) + mRs.Fields(16)
                GridOAProd.TextMatrix(i, 18) = Val(GridOAProd.TextMatrix(i, 18)) + mRs.Fields(17)
                GridOAProd.TextMatrix(i, 19) = Val(GridOAProd.TextMatrix(i, 19)) + mRs.Fields(18)
                GridOAProd.TextMatrix(i, 20) = Val(GridOAProd.TextMatrix(i, 20)) + mRs.Fields(19)
                GridOAProd.TextMatrix(i, 21) = Val(GridOAProd.TextMatrix(i, 21)) + mRs.Fields(20)
                GridOAProd.TextMatrix(i, 22) = Val(GridOAProd.TextMatrix(i, 22)) + mRs.Fields(21)
                GridOAProd.TextMatrix(i, 23) = Val(GridOAProd.TextMatrix(i, 23)) + mRs.Fields(22)
                GridOAProd.TextMatrix(i, 24) = Val(GridOAProd.TextMatrix(i, 24)) + mRs.Fields(23)
                GridOAProd.TextMatrix(i, 25) = Val(GridOAProd.TextMatrix(i, 25)) + mRs.Fields(24)
                GridOAProd.TextMatrix(i, 26) = Val(GridOAProd.TextMatrix(i, 26)) + mRs.Fields(25)
                GridOAProd.TextMatrix(i, 27) = Val(GridOAProd.TextMatrix(i, 27)) + mRs.Fields(26)
             ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOAProd.TextMatrix(i + 1, 1) = "SSTS & SSUS"
                GridOAProd.TextMatrix(i + 1, 2) = Val(GridOAProd.TextMatrix(i + 1, 2)) + mRs.Fields(1)
                GridOAProd.TextMatrix(i + 1, 3) = Val(GridOAProd.TextMatrix(i + 1, 3)) + mRs.Fields(2)
                GridOAProd.TextMatrix(i + 1, 4) = Val(GridOAProd.TextMatrix(i + 1, 4)) + mRs.Fields(3)
                GridOAProd.TextMatrix(i + 1, 5) = Val(GridOAProd.TextMatrix(i + 1, 5)) + mRs.Fields(4)
                GridOAProd.TextMatrix(i + 1, 6) = Val(GridOAProd.TextMatrix(i + 1, 6)) + mRs.Fields(5)
                GridOAProd.TextMatrix(i + 1, 7) = Val(GridOAProd.TextMatrix(i + 1, 7)) + mRs.Fields(6)
                GridOAProd.TextMatrix(i + 1, 8) = Val(GridOAProd.TextMatrix(i + 1, 8)) + mRs.Fields(7)
                GridOAProd.TextMatrix(i + 1, 9) = Val(GridOAProd.TextMatrix(i + 1, 9)) + mRs.Fields(8)
                GridOAProd.TextMatrix(i + 1, 10) = Val(GridOAProd.TextMatrix(i + 1, 10)) + mRs.Fields(9)
                GridOAProd.TextMatrix(i + 1, 11) = Val(GridOAProd.TextMatrix(i + 1, 11)) + mRs.Fields(10)
                GridOAProd.TextMatrix(i + 1, 12) = Val(GridOAProd.TextMatrix(i + 1, 12)) + mRs.Fields(11)
                GridOAProd.TextMatrix(i + 1, 13) = Val(GridOAProd.TextMatrix(i + 1, 13)) + mRs.Fields(12)
                GridOAProd.TextMatrix(i + 1, 14) = Val(GridOAProd.TextMatrix(i + 1, 14)) + mRs.Fields(13)
                GridOAProd.TextMatrix(i + 1, 15) = Val(GridOAProd.TextMatrix(i + 1, 15)) + mRs.Fields(14)
                GridOAProd.TextMatrix(i + 1, 16) = Val(GridOAProd.TextMatrix(i + 1, 16)) + mRs.Fields(15)
                GridOAProd.TextMatrix(i + 1, 17) = Val(GridOAProd.TextMatrix(i + 1, 17)) + mRs.Fields(16)
                GridOAProd.TextMatrix(i + 1, 18) = Val(GridOAProd.TextMatrix(i + 1, 18)) + mRs.Fields(17)
                GridOAProd.TextMatrix(i + 1, 19) = Val(GridOAProd.TextMatrix(i + 1, 19)) + mRs.Fields(18)
                GridOAProd.TextMatrix(i + 1, 20) = Val(GridOAProd.TextMatrix(i + 1, 20)) + mRs.Fields(19)
                GridOAProd.TextMatrix(i + 1, 21) = Val(GridOAProd.TextMatrix(i + 1, 21)) + mRs.Fields(20)
                GridOAProd.TextMatrix(i + 1, 22) = Val(GridOAProd.TextMatrix(i + 1, 22)) + mRs.Fields(21)
                GridOAProd.TextMatrix(i + 1, 23) = Val(GridOAProd.TextMatrix(i + 1, 23)) + mRs.Fields(22)
                GridOAProd.TextMatrix(i + 1, 24) = Val(GridOAProd.TextMatrix(i + 1, 24)) + mRs.Fields(23)
                GridOAProd.TextMatrix(i + 1, 25) = Val(GridOAProd.TextMatrix(i + 1, 25)) + mRs.Fields(24)
                GridOAProd.TextMatrix(i + 1, 26) = Val(GridOAProd.TextMatrix(i + 1, 26)) + mRs.Fields(25)
                GridOAProd.TextMatrix(i + 1, 27) = Val(GridOAProd.TextMatrix(i + 1, 27)) + mRs.Fields(26)
             ElseIf mRs.Fields(0) = "SSBS" Then
                GridOAProd.TextMatrix(i + 2, 1) = "SSBS"
                GridOAProd.TextMatrix(i + 2, 2) = Val(GridOAProd.TextMatrix(i + 2, 2)) + mRs.Fields(1)
                GridOAProd.TextMatrix(i + 2, 3) = Val(GridOAProd.TextMatrix(i + 2, 3)) + mRs.Fields(2)
                GridOAProd.TextMatrix(i + 2, 4) = Val(GridOAProd.TextMatrix(i + 2, 4)) + mRs.Fields(3)
                GridOAProd.TextMatrix(i + 2, 5) = Val(GridOAProd.TextMatrix(i + 2, 5)) + mRs.Fields(4)
                GridOAProd.TextMatrix(i + 2, 6) = Val(GridOAProd.TextMatrix(i + 2, 6)) + mRs.Fields(5)
                GridOAProd.TextMatrix(i + 2, 7) = Val(GridOAProd.TextMatrix(i + 2, 7)) + mRs.Fields(6)
                GridOAProd.TextMatrix(i + 2, 8) = Val(GridOAProd.TextMatrix(i + 2, 8)) + mRs.Fields(7)
                GridOAProd.TextMatrix(i + 2, 9) = Val(GridOAProd.TextMatrix(i + 2, 9)) + mRs.Fields(8)
                GridOAProd.TextMatrix(i + 2, 10) = Val(GridOAProd.TextMatrix(i + 2, 10)) + mRs.Fields(9)
                GridOAProd.TextMatrix(i + 2, 11) = Val(GridOAProd.TextMatrix(i + 2, 11)) + mRs.Fields(10)
                GridOAProd.TextMatrix(i + 2, 12) = Val(GridOAProd.TextMatrix(i + 2, 12)) + mRs.Fields(11)
                GridOAProd.TextMatrix(i + 2, 13) = Val(GridOAProd.TextMatrix(i + 2, 13)) + mRs.Fields(12)
                GridOAProd.TextMatrix(i + 2, 14) = Val(GridOAProd.TextMatrix(i + 2, 14)) + mRs.Fields(13)
                GridOAProd.TextMatrix(i + 2, 15) = Val(GridOAProd.TextMatrix(i + 2, 15)) + mRs.Fields(14)
                GridOAProd.TextMatrix(i + 2, 16) = Val(GridOAProd.TextMatrix(i + 2, 16)) + mRs.Fields(15)
                GridOAProd.TextMatrix(i + 2, 17) = Val(GridOAProd.TextMatrix(i + 2, 17)) + mRs.Fields(16)
                GridOAProd.TextMatrix(i + 2, 18) = Val(GridOAProd.TextMatrix(i + 2, 18)) + mRs.Fields(17)
                GridOAProd.TextMatrix(i + 2, 19) = Val(GridOAProd.TextMatrix(i + 2, 19)) + mRs.Fields(18)
                GridOAProd.TextMatrix(i + 2, 20) = Val(GridOAProd.TextMatrix(i + 2, 20)) + mRs.Fields(19)
                GridOAProd.TextMatrix(i + 2, 21) = Val(GridOAProd.TextMatrix(i + 2, 21)) + mRs.Fields(20)
                GridOAProd.TextMatrix(i + 2, 22) = Val(GridOAProd.TextMatrix(i + 2, 22)) + mRs.Fields(21)
                GridOAProd.TextMatrix(i + 2, 23) = Val(GridOAProd.TextMatrix(i + 2, 23)) + mRs.Fields(22)
                GridOAProd.TextMatrix(i + 2, 24) = Val(GridOAProd.TextMatrix(i + 2, 24)) + mRs.Fields(23)
                GridOAProd.TextMatrix(i + 2, 25) = Val(GridOAProd.TextMatrix(i + 2, 25)) + mRs.Fields(24)
                GridOAProd.TextMatrix(i + 2, 26) = Val(GridOAProd.TextMatrix(i + 2, 26)) + mRs.Fields(25)
                GridOAProd.TextMatrix(i + 2, 27) = Val(GridOAProd.TextMatrix(i + 2, 27)) + mRs.Fields(26)
             ElseIf mRs.Fields(0) = "S.S. ROUND BAR" Or mRs.Fields(0) = "S.S.R.Bar" Then
                GridOAProd.TextMatrix(i + 3, 1) = "S.S.R.Bar"
                GridOAProd.TextMatrix(i + 3, 2) = Val(GridOAProd.TextMatrix(i + 3, 2)) + mRs.Fields(1)
                GridOAProd.TextMatrix(i + 3, 3) = Val(GridOAProd.TextMatrix(i + 3, 3)) + mRs.Fields(2)
                GridOAProd.TextMatrix(i + 3, 4) = Val(GridOAProd.TextMatrix(i + 3, 4)) + mRs.Fields(3)
                GridOAProd.TextMatrix(i + 3, 5) = Val(GridOAProd.TextMatrix(i + 3, 5)) + mRs.Fields(4)
                GridOAProd.TextMatrix(i + 3, 6) = Val(GridOAProd.TextMatrix(i + 3, 6)) + mRs.Fields(5)
                GridOAProd.TextMatrix(i + 3, 7) = Val(GridOAProd.TextMatrix(i + 3, 7)) + mRs.Fields(6)
                GridOAProd.TextMatrix(i + 3, 8) = Val(GridOAProd.TextMatrix(i + 3, 8)) + mRs.Fields(7)
                GridOAProd.TextMatrix(i + 3, 9) = Val(GridOAProd.TextMatrix(i + 3, 9)) + mRs.Fields(8)
                GridOAProd.TextMatrix(i + 3, 10) = Val(GridOAProd.TextMatrix(i + 3, 10)) + mRs.Fields(9)
                GridOAProd.TextMatrix(i + 3, 11) = Val(GridOAProd.TextMatrix(i + 3, 11)) + mRs.Fields(10)
                GridOAProd.TextMatrix(i + 3, 12) = Val(GridOAProd.TextMatrix(i + 3, 12)) + mRs.Fields(11)
                GridOAProd.TextMatrix(i + 3, 13) = Val(GridOAProd.TextMatrix(i + 3, 13)) + mRs.Fields(12)
                GridOAProd.TextMatrix(i + 3, 14) = Val(GridOAProd.TextMatrix(i + 3, 14)) + mRs.Fields(13)
                GridOAProd.TextMatrix(i + 3, 15) = Val(GridOAProd.TextMatrix(i + 3, 15)) + mRs.Fields(14)
                GridOAProd.TextMatrix(i + 3, 16) = Val(GridOAProd.TextMatrix(i + 3, 16)) + mRs.Fields(15)
                GridOAProd.TextMatrix(i + 3, 17) = Val(GridOAProd.TextMatrix(i + 3, 17)) + mRs.Fields(16)
                GridOAProd.TextMatrix(i + 3, 18) = Val(GridOAProd.TextMatrix(i + 3, 18)) + mRs.Fields(17)
                GridOAProd.TextMatrix(i + 3, 19) = Val(GridOAProd.TextMatrix(i + 3, 19)) + mRs.Fields(18)
                GridOAProd.TextMatrix(i + 3, 20) = Val(GridOAProd.TextMatrix(i + 3, 20)) + mRs.Fields(19)
                GridOAProd.TextMatrix(i + 3, 21) = Val(GridOAProd.TextMatrix(i + 3, 21)) + mRs.Fields(20)
                GridOAProd.TextMatrix(i + 3, 22) = Val(GridOAProd.TextMatrix(i + 3, 22)) + mRs.Fields(21)
                GridOAProd.TextMatrix(i + 3, 23) = Val(GridOAProd.TextMatrix(i + 3, 23)) + mRs.Fields(22)
                GridOAProd.TextMatrix(i + 3, 24) = Val(GridOAProd.TextMatrix(i + 3, 24)) + mRs.Fields(23)
                GridOAProd.TextMatrix(i + 3, 25) = Val(GridOAProd.TextMatrix(i + 3, 25)) + mRs.Fields(24)
                GridOAProd.TextMatrix(i + 3, 26) = Val(GridOAProd.TextMatrix(i + 3, 26)) + mRs.Fields(25)
                GridOAProd.TextMatrix(i + 3, 27) = Val(GridOAProd.TextMatrix(i + 3, 27)) + mRs.Fields(26)
             ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSEST" Then
                GridOAProd.TextMatrix(i + 4, 1) = "SSESP & SSEST"
                GridOAProd.TextMatrix(i + 4, 2) = Val(GridOAProd.TextMatrix(i + 4, 2)) + mRs.Fields(1)
                GridOAProd.TextMatrix(i + 4, 3) = Val(GridOAProd.TextMatrix(i + 4, 3)) + mRs.Fields(2)
                GridOAProd.TextMatrix(i + 4, 4) = Val(GridOAProd.TextMatrix(i + 4, 4)) + mRs.Fields(3)
                GridOAProd.TextMatrix(i + 4, 5) = Val(GridOAProd.TextMatrix(i + 4, 5)) + mRs.Fields(4)
                GridOAProd.TextMatrix(i + 4, 6) = Val(GridOAProd.TextMatrix(i + 4, 6)) + mRs.Fields(5)
                GridOAProd.TextMatrix(i + 4, 7) = Val(GridOAProd.TextMatrix(i + 4, 7)) + mRs.Fields(6)
                GridOAProd.TextMatrix(i + 4, 8) = Val(GridOAProd.TextMatrix(i + 4, 8)) + mRs.Fields(7)
                GridOAProd.TextMatrix(i + 4, 9) = Val(GridOAProd.TextMatrix(i + 4, 9)) + mRs.Fields(8)
                GridOAProd.TextMatrix(i + 4, 10) = Val(GridOAProd.TextMatrix(i + 4, 10)) + mRs.Fields(9)
                GridOAProd.TextMatrix(i + 4, 11) = Val(GridOAProd.TextMatrix(i + 4, 11)) + mRs.Fields(10)
                GridOAProd.TextMatrix(i + 4, 12) = Val(GridOAProd.TextMatrix(i + 4, 12)) + mRs.Fields(11)
                GridOAProd.TextMatrix(i + 4, 13) = Val(GridOAProd.TextMatrix(i + 4, 13)) + mRs.Fields(12)
                GridOAProd.TextMatrix(i + 4, 14) = Val(GridOAProd.TextMatrix(i + 4, 14)) + mRs.Fields(13)
                GridOAProd.TextMatrix(i + 4, 15) = Val(GridOAProd.TextMatrix(i + 4, 15)) + mRs.Fields(14)
                GridOAProd.TextMatrix(i + 4, 16) = Val(GridOAProd.TextMatrix(i + 4, 16)) + mRs.Fields(15)
                GridOAProd.TextMatrix(i + 4, 17) = Val(GridOAProd.TextMatrix(i + 4, 17)) + mRs.Fields(16)
                GridOAProd.TextMatrix(i + 4, 18) = Val(GridOAProd.TextMatrix(i + 4, 18)) + mRs.Fields(17)
                GridOAProd.TextMatrix(i + 4, 19) = Val(GridOAProd.TextMatrix(i + 4, 19)) + mRs.Fields(18)
                GridOAProd.TextMatrix(i + 4, 20) = Val(GridOAProd.TextMatrix(i + 4, 20)) + mRs.Fields(19)
                GridOAProd.TextMatrix(i + 4, 21) = Val(GridOAProd.TextMatrix(i + 4, 21)) + mRs.Fields(20)
                GridOAProd.TextMatrix(i + 4, 22) = Val(GridOAProd.TextMatrix(i + 4, 22)) + mRs.Fields(21)
                GridOAProd.TextMatrix(i + 4, 23) = Val(GridOAProd.TextMatrix(i + 4, 23)) + mRs.Fields(22)
                GridOAProd.TextMatrix(i + 4, 24) = Val(GridOAProd.TextMatrix(i + 4, 24)) + mRs.Fields(23)
                GridOAProd.TextMatrix(i + 4, 25) = Val(GridOAProd.TextMatrix(i + 4, 25)) + mRs.Fields(24)
                GridOAProd.TextMatrix(i + 4, 26) = Val(GridOAProd.TextMatrix(i + 4, 26)) + mRs.Fields(25)
                GridOAProd.TextMatrix(i + 4, 27) = Val(GridOAProd.TextMatrix(i + 4, 27)) + mRs.Fields(26)
             
             End If
             ''SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar'
                    mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    GridOAProd.TextMatrix(i + 4, 1) = "SSESP & SSEST"
    i = i + 5
   'Previous year sales fittings
    GridOAProd.Rows = GridOAProd.Rows + 1
      
      mStr = " Select 'Fittings' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(abs(taxable)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'   Then abs(taxable) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then abs(taxable) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Branch ='HO' And Type in ('EXS') And code in (Select Code From Itemmaster I Where grp in ('100573'))  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '" + mYearCode + "'   And Type in ('EXS') And TotQty<>0)  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = mRs.Fields(0)
            GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
            GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
            GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
            GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
            GridOAProd.TextMatrix(i, 6) = mRs.Fields(5)
            GridOAProd.TextMatrix(i, 7) = mRs.Fields(6)
            GridOAProd.TextMatrix(i, 8) = mRs.Fields(7)
            GridOAProd.TextMatrix(i, 9) = mRs.Fields(8)
            GridOAProd.TextMatrix(i, 10) = mRs.Fields(9)
            GridOAProd.TextMatrix(i, 11) = mRs.Fields(10)
            GridOAProd.TextMatrix(i, 12) = mRs.Fields(11)
            GridOAProd.TextMatrix(i, 13) = mRs.Fields(12)
            GridOAProd.TextMatrix(i, 14) = mRs.Fields(13)
            GridOAProd.TextMatrix(i, 15) = mRs.Fields(14)
            GridOAProd.TextMatrix(i, 16) = mRs.Fields(15)
            GridOAProd.TextMatrix(i, 17) = mRs.Fields(16)
            GridOAProd.TextMatrix(i, 18) = mRs.Fields(17)
            GridOAProd.TextMatrix(i, 19) = mRs.Fields(18)
            GridOAProd.TextMatrix(i, 20) = mRs.Fields(19)
            GridOAProd.TextMatrix(i, 21) = mRs.Fields(20)
            GridOAProd.TextMatrix(i, 22) = mRs.Fields(21)
            GridOAProd.TextMatrix(i, 23) = mRs.Fields(22)
            GridOAProd.TextMatrix(i, 24) = mRs.Fields(23)
            GridOAProd.TextMatrix(i, 25) = mRs.Fields(24)
            GridOAProd.TextMatrix(i, 26) = mRs.Fields(25)
            GridOAProd.TextMatrix(i, 27) = mRs.Fields(26)
            i = i + 1
            GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    
    For i = 1 To GridOAProd.Rows - 1
        For n = 1 To GridOAProd.Cols - 1
            GridOAProd.ColWidth(n) = 1200
            If i > 5 Then
            GridOAProd.Row = i
            GridOAProd.Col = n
            GridOAProd.CellBackColor = vbWhite
            End If
        Next
    Next
    
    'GridOAProd.Rows = GridOAProd.Rows - 1
    Gridsales.Top = 0
    Gridsales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    Grid.ColWidth(0) = 0
    Gridsales.ScrollBars = flexScrollBarBoth
    Grid.ScrollBars = flexScrollBarBoth
    GridOAProd.ScrollBars = flexScrollBarBoth
    Gridsales.Left = CmdOABook.Width + 500
    GridOA.Visible = False
    Gridsales.Height = Gridsales.Rows * 450
    GridOAProd.Top = Gridsales.Height - 500
    GridOAProd.Height = GridOA.Rows * 450
    Gridsales.Rows = Gridsales.Rows - 1
    GridOAProd.Left = Gridsales.Left
    Grid.Left = GridOAProd.Left
    GridOAProd.Visible = True
    Gridsales.Visible = True
    GridOAProd.Top = Gridsales.Height
    'GridOAProd.Top = 0
    'Grid.Visible = True
    'Grid.Width = GridSales.Width
    'Grid.Left = GridSales.Left
    'Grid.Top = GridSales.Height + GridOAProd.Height + 500
    Grid.Visible = False
    GridOAProd.Height = GridOAProd.Rows * 500
    GridOAProd.Width = Gridsales.Width
    GridOAProd.Left = 100
    GridOAProd.Left = Gridsales.Left
    GridOAProd.Rows = GridOAProd.Rows - 1
    Gridsales.Rows = Gridsales.Rows - 1
    Gridsales.Width = Gridsales.Width - 1000
    GridOAProd.Width = Gridsales.Width
    GridOAProd.FixedCols = 4
    Gridsales.FixedCols = 4
    GridOAProd.GridLinesFixed = flexGridInset
    Gridsales.GridLinesFixed = flexGridInset
    
    GridOAProd.FixedRows = 2
    Gridsales.FixedRows = 2
    Gridsales.BorderStyle = flexBorderSingle
    GridOAProd.BorderStyle = flexBorderSingle
    
    For z = 4 To Gridsales.Cols - 1
        Gridsales.TextMatrix(1, z) = " "
    Next
    Gridsales.MergeRow(4) = True
    For z = 4 To GridOAProd.Cols - 1
        GridOAProd.TextMatrix(1, z) = " "
    Next
    GridOAProd.MergeRow(4) = True
    
    For z = 1 To Gridsales.Cols - 1
        Gridsales.TextMatrix(0, z) = " "
    Next
    Gridsales.MergeRow(0) = True
    For z = 1 To GridOAProd.Cols - 1
        GridOAProd.TextMatrix(0, z) = " "
    Next
    GridOAProd.MergeRow(0) = True
    
End Function

Private Sub CmdOABook_Click()
    frmmain.StatusBar1.Panels(1).text = "ORDER BOOKING"
    GridDom.Visible = True:     GridHR.Visible = False:    Grid.Visible = True:    Gridsales.Visible = True:    GridOA.Visible = True:    GridPO.Visible = False
    Gridsales.ScrollBars = flexScrollBarBoth: Dim n As Integer, m As Integer
    Gridsales.Clear:     GridOA.Clear:    GridOAProd.Clear: GridOAProd.FixedCols = 0:   Gridsales.FixedCols = 0
    Dim mRs As New ADODB.Recordset, mYearCode As String, mOatype As String
    mYearCode = GetYearCode(Now):    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = " Select " _
    & " Round(isnull(Sum(Qty),0),0) as Qty,Round(isnull(Sum(isnull(Ordersstk.Qty,0)*isnull(Rate,0)),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then isnull(Abs(Qty),0) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then isnull(Abs(Qty*rate),0) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Branch = 'Ho' And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '" + mYearCode + "' and cancflag = 0 And Subtype = 'OS' And (Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW') or Code like 'SSFC%')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Cols = 6:    Gridsales.Rows = 4:    Gridsales.FixedRows = 3:    Gridsales.Col = 0:    Gridsales.Row = 0
    Gridsales.CellFontBold = True:    Gridsales.CellFontSize = 11:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True:    Gridsales.ColWidth(0) = 1600:    Gridsales.RowHeight(0) = 450
    Dim i As Integer
    For i = 1 To 3
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Gridsales.TextMatrix(0, 1) = "CURRENT YEAR":    Gridsales.TextMatrix(0, 2) = "CURRENT YEAR":    Gridsales.TextMatrix(0, 3) = "CURRENT YEAR"
    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(0) = True:    Gridsales.TextMatrix(1, 1) = " "
    Gridsales.TextMatrix(1, 2) = "Qty":    Gridsales.TextMatrix(1, 3) = "Value":    Gridsales.TextMatrix(1, 4) = "Qty"
    Gridsales.TextMatrix(1, 5) = "Value":    Gridsales.TextMatrix(0, 4) = "CURRENT MONTH":    Gridsales.TextMatrix(0, 5) = "CURRENT MONTH"
    Gridsales.Col = 4:    Gridsales.Row = 1:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(0) = True
    For i = 3 To 4
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
    Next
    For i = 0 To 1
        Gridsales.Row = i
        Gridsales.Col = 0
        Gridsales.CellBackColor = vbWhite
        Gridsales.Col = 1
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 2
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 3
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 4
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 5
        Gridsales.CellBackColor = &HC0FFC0
    Next
    Gridsales.FixedRows = 1:    Gridsales.Rows = Gridsales.Rows + 1:    Gridsales.TextMatrix(1, 0) = "Order Booking"
    Gridsales.Col = 0:    Gridsales.Row = 2:    Gridsales.CellFontBold = True:    Gridsales.CellFontSize = 10:    Gridsales.CellForeColor = vbBlack
    Gridsales.GridLinesFixed = flexGridNone
    i = 3
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.TextMatrix(i, 2) = mRs.Fields(0)
            Gridsales.TextMatrix(i, 3) = mRs.Fields(1)
            Gridsales.TextMatrix(i, 4) = mRs.Fields(2)
            Gridsales.TextMatrix(i, 5) = mRs.Fields(3)
            mQty = mQty + mRs.Fields(0)
            mVal = mVal + mRs.Fields(1)
            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
            mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 1
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 2
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 3
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 4
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 5
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next
    Gridsales.Height = Gridsales.Rows * 450
    i = 2
    For n = 1 To 4
        Gridsales.Col = n
        Gridsales.Row = i
        Gridsales.CellAlignment = flexAlignRightBottom
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Dim Y As Integer
    
    For n = 3 To 3
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = vbWhite
        Next
    Next
    
    Gridsales.TextMatrix(2, 1) = "EXPORT & DOMESTIC":    Gridsales.TextMatrix(2, 2) = "EXPORT & DOMESTIC":    Gridsales.TextMatrix(2, 3) = "EXPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 4) = "EXPORT & DOMESTIC":    Gridsales.TextMatrix(2, 5) = "EXPORT & DOMESTIC"
    Gridsales.Col = 1:    Gridsales.Row = 2:    Gridsales.CellAlignment = flexAlignCenterTop:    Gridsales.CellBackColor = vbGreen
    Gridsales.CellFontBold = True:    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(2) = True
    Gridsales.Row = 1:    Gridsales.Col = 1:    Gridsales.CellBackColor = &HC0FFC0:    Gridsales.CellFontBold = True
    Gridsales.Width = frmmain.Width / 2:    mYearCode = GetYearCode(Now)
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And  Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST')  And Branch = 'HO'   Group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = 4:    Gridsales.Rows = 10
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                Gridsales.TextMatrix(4, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(4, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(4, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(4, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                Gridsales.TextMatrix(5, 2) = Val(Gridsales.TextMatrix(5, 2)) + Val(mRs.Fields(1))
                Gridsales.TextMatrix(5, 3) = Val(Gridsales.TextMatrix(5, 3)) + Val(mRs.Fields(2))
                Gridsales.TextMatrix(5, 4) = Val(Gridsales.TextMatrix(5, 4)) + Val(mRs.Fields(3))
                Gridsales.TextMatrix(5, 5) = Val(Gridsales.TextMatrix(5, 5)) + Val(mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSBS" Then
                Gridsales.TextMatrix(6, 2) = Val(Gridsales.TextMatrix(6, 2)) + Val(mRs.Fields(1))
                Gridsales.TextMatrix(6, 3) = Val(Gridsales.TextMatrix(6, 3)) + mRs.Fields(2)
                Gridsales.TextMatrix(6, 4) = Val(Gridsales.TextMatrix(6, 4)) + mRs.Fields(3)
                Gridsales.TextMatrix(6, 5) = Val(Gridsales.TextMatrix(6, 5)) + mRs.Fields(4)
            ''SSWET','SSSET','SSWT'
            ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSSET" Or mRs.Fields(0) = "SSEST" Then
                Gridsales.TextMatrix(7, 2) = Val(Gridsales.TextMatrix(7, 2)) + Val(mRs.Fields(1))
                Gridsales.TextMatrix(7, 3) = Val(Gridsales.TextMatrix(7, 3)) + Val(mRs.Fields(2))
                Gridsales.TextMatrix(7, 4) = Val(Gridsales.TextMatrix(7, 4)) + Val(mRs.Fields(3))
                Gridsales.TextMatrix(7, 5) = Val(Gridsales.TextMatrix(7, 5)) + Val(mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSWET" Then
                Gridsales.TextMatrix(8, 2) = Val(Gridsales.TextMatrix(8, 2)) + Val(mRs.Fields(1))
                Gridsales.TextMatrix(8, 3) = Val(Gridsales.TextMatrix(8, 3)) + Val(mRs.Fields(2))
                Gridsales.TextMatrix(8, 4) = Val(Gridsales.TextMatrix(8, 4)) + Val(mRs.Fields(3))
                Gridsales.TextMatrix(8, 5) = Val(Gridsales.TextMatrix(8, 5)) + Val(mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Or mRs.Fields(0) = "SSWST" Then
                Gridsales.TextMatrix(9, 2) = Val(Gridsales.TextMatrix(9, 2)) + Val(mRs.Fields(1))
                Gridsales.TextMatrix(9, 3) = Val(Gridsales.TextMatrix(9, 3)) + Val(mRs.Fields(2))
                Gridsales.TextMatrix(9, 4) = Val(Gridsales.TextMatrix(9, 4)) + Val(mRs.Fields(3))
                Gridsales.TextMatrix(9, 5) = Val(Gridsales.TextMatrix(9, 5)) + Val(mRs.Fields(4))
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    m = 0
    
    Gridsales.TextMatrix(4, 1) = "SSPS"
    Gridsales.TextMatrix(5, 1) = "SSTS & SSUS"
    Gridsales.TextMatrix(6, 1) = "SSBS"
    Gridsales.TextMatrix(7, 1) = "E.P. SEAMLESS"
    Gridsales.TextMatrix(8, 1) = "E.P. WELDED"
    Gridsales.TextMatrix(9, 1) = "WELDED"
    
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next
    Gridsales.Height = Gridsales.Rows * 500
    'Added SSFC
    i = 10
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And  Cancflag =0  And Subtype ='OS' And YearCode='" + mYearCode + "' And Code Like 'SSFC%'  And Branch = 'HO'   Group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    'i = Gridsales.Rows - 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "FLANGES"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
                    Gridsales.TextMatrix(i, 1) = "FLANGES"
    
    End If
    mRs.Close
   '10
    mOatype = ReadFile1(App.Path + "\TfatOAType10.inf")
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And cancflag = 0  And Subtype = 'OS'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = Gridsales.Rows - 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "10"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
                Gridsales.TextMatrix(i, 1) = "10"
    End If
    mRs.Close
   '11
    mOatype = ReadFile1(App.Path + "\TfatOAType11.inf")
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridNone
    Gridsales.Width = frmmain.Width - 600
    Dim x As Integer
    For x = 1 To 5
        Gridsales.Col = x
        Gridsales.Row = 4
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
    Next
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "11"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "11"
    End If
    mRs.Close
    '20
    mYearCode = GetYearCode(Now)
    '20
    mOatype = ReadFile1(App.Path + "\TfatOAType20.inf")
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty2*UnitRate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty2*UNitrate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '" + mYearCode + "' And cancflag = 0  And Subtype = 'OS' And Code in (Select code from itemmaster Where GRP in ( '100573')) "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "20"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "20"
    End If
    mRs.Close
    '24
    mOatype = ReadFile1(App.Path + "\TfatOAType24.inf")
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty2*UnitRate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty2*Unitrate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' And Code in (Select code from itemmaster Where GRP in ( '100573')) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "24"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "24"
    End If
    mRs.Close
    '40
    mOatype = ReadFile1(App.Path + "\TfatOAType40.inf")
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '" + mYearCode + "' And cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridNone
    Gridsales.Width = frmmain.Width - 600
   ' Dim x As Integer
    For x = 1 To 5
        Gridsales.Col = x
        Gridsales.Row = 4
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
    Next
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "40"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "40"
    End If
    mRs.Close
    '42
     mOatype = ReadFile1(App.Path + "\TfatOAType42.inf")
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And cancflag = 0  And Subtype = 'OS'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "42"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "42"
    End If
    mRs.Close
    '44
    mOatype = ReadFile1(App.Path + "\TfatOAType44.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "44"
                Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
   Else
       Gridsales.TextMatrix(i, 1) = "44"
    End If
    mRs.Close
    '60
    mOatype = ReadFile1(App.Path + "\TfatOAType60.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And Yearcode = '" + mYearCode + "' And cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "60"
                Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "60"
    End If
    mRs.Close
   '61
    mOatype = ReadFile1(App.Path + "\TfatOAType61.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "61"
                Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "61"
    End If
    mRs.Close
    '70
    mOatype = ReadFile1(App.Path + "\TfatOAType70.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "70"
                Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "70"
    End If
    mRs.Close
    '71
    mOatype = ReadFile1(App.Path + "\TfatOAType71.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And Yearcode = '" + mYearCode + "' And cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "71"
                Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "71"
    End If
    mRs.Close
    '72
    mOatype = ReadFile1(App.Path + "\TfatOAType72.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1: i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "72"
                Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "72"
    End If
    mRs.Close
    '73
    mOatype = ReadFile1(App.Path + "\TfatOAType73.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1: i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "73"
                Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "73"
    End If
    mRs.Close
    'Srinox
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And  Branch = 'HO' And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' And Party = '079114319'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "Srinox"
                Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "Srinox"
    End If
    mRs.Close
    '32
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
     If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = " Select Ordersstk.xOd ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt," _
    & " isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot, " _
    & " isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt into TmpTableOD from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And Branch = 'HO' And Yearcode = '" + mYearCode + "' And cancflag = 0  And Subtype = 'OS' And Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') group By xOd "
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select ' ',Sum(Qty) as Qty,Sum(AMt) as Amt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=32.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "32 & Below"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "32 & Below"
    End If
    mRs.Close
    
    '61
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
     If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = " Select Ordersstk.xOd ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt," _
    & " isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot, " _
    & " isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt into TmpTableOD from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) " _
    & " And Branch = 'HO' And Yearcode = '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST','SSMP','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST')  group By xOd "
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select ' ',Sum(Qty) as Qty,Sum(AMt) as Amt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=61.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "61 & Below"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
       Gridsales.TextMatrix(i, 1) = "61 & Below"
    End If
    mRs.Close
    m = 0
    
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1700
    Next
    Gridsales.Width = m
    Gridsales.ColWidth(0) = 0
    Gridsales.Left = 100
    
    
    GetOAExp
    getOADOM
    m = 0
    
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1710
    Next
    Gridsales.Width = m - 100
    Gridsales.Height = Gridsales.Rows * 500
    Gridsales.Cols = 6
   
   m = 0
   For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1710
   Next
   GridOA.Width = m
   m = 0
   For n = 1 To GridDom.Cols - 1
        GridDom.ColWidth(n) = 1700
        m = m + 1780
   Next
   Gridsales.Rows = 27
   GridDom.Rows = 27
   GridOA.Rows = 27
   GridDom.Width = m
   Gridsales.Width = m
   GridOA.Width = m
   Gridsales.Height = Gridsales.Rows * 400
   Gridsales.Height = Gridsales.Height + (4 * 370)
   GridDom.Height = Gridsales.Height
   GridOA.Height = Gridsales.Height
   
   GridPO.Top = Gridsales.Height + 300
   Grid.Top = GridPO.Top
   GridFittings.Top = Grid.Top
   
   If Val(Screen.Height) < Val(GridPO.Top) Then
        GridDom.Height = Screen.Height - (GridPO.Height + 400)
        Gridsales.Height = Screen.Height - (GridPO.Height + 400)
        GridOA.Height = Screen.Height - (GridPO.Height + 400)
   Else
       GridDom.Height = Screen.Height - (GridPO.Height + 400)
       Gridsales.Height = Screen.Height - (GridPO.Height + 400)
       GridOA.Height = Screen.Height - (GridPO.Height + 400)
   End If
   Gridsales.ScrollBars = flexScrollBarBoth
   GridDom.ScrollBars = flexScrollBarBoth
   GridOA.ScrollBars = flexScrollBarBoth
   
'   Gridsales.Height = Gridsales.Height - 30
'   GridDom.Height = GridDom.Height - 30
'   GridOA.Height = GridOA.Height - 30
   
End Sub
Private Function GetOAExp()
'EXPORT OA
Dim mYearCode As String
mYearCode = GetYearCode(Now)
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    GridOAProd.ColWidth(0) = 0
    GridOA.Cols = 8
    GridOA.Rows = 4
    GridOA.Col = 0
    GridOA.Row = 0
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 11
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontName = "Tahoma"
    GridOA.CellFontUnderline = True
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.Width = Gridsales.Width
    GridOA.Left = Gridsales.Width
    GridOA.Top = Gridsales.Top
    GridOA.Cols = Gridsales.Cols
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    GridOA.TextMatrix(0, 1) = "CURRENT YEAR"
    GridOA.TextMatrix(0, 2) = "CURRENT YEAR"
    GridOA.TextMatrix(0, 3) = "CURRENT YEAR"
    GridOA.Col = 2
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    GridOA.TextMatrix(1, 1) = "Code"
    GridOA.TextMatrix(1, 2) = "Qty"
    GridOA.TextMatrix(1, 3) = "Value"
    GridOA.TextMatrix(0, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(0, 5) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 4) = "Qty"
    GridOA.TextMatrix(1, 5) = "Value"
    GridOA.Row = 1
    GridOA.Col = 1
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 2
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 3
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 4
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 5
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.TextMatrix(2, 1) = "EXPORT "
    GridOA.TextMatrix(2, 2) = "EXPORT "
    GridOA.TextMatrix(2, 3) = "EXPORT "
    GridOA.TextMatrix(2, 4) = "EXPORT "
    GridOA.TextMatrix(2, 5) = "EXPORT "
    GridOA.TextMatrix(2, 0) = "-"
    GridOA.MergeRow(2) = True
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 2
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    GridOA.Col = 4
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellBackColor = &HC0FFC0
    GridOA.CellFontBold = True
    GridOA.MergeRow(0) = True
    For i = 4 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    For i = 1 To GridOA.Cols - 1
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 8
        GridOA.CellForeColor = vbBlack
    Next
    GridOA.Rows = GridOA.Rows + 1
    GridOA.Col = 0
    GridOA.Row = 3
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 10
    GridOA.CellForeColor = vbBlack
    GridOA.FixedRows = 1
    Dim mRs As New ADODB.Recordset
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And (Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') or Code like 'SSFC%') And Branch = 'HO'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    GridOA.Width = frmmain.Width - 600
    GridOA.Rows = 8
    GridOA.Rows = 25
    GridOA.Top = Gridsales.Top
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(3, 1) = "TOTAL"
            GridOA.Row = 3
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(3, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(3, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(3, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(3, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') And  Branch = 'HO' Group by code "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    For i = 5 To 15
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = i
            GridOA.CellBackColor = vbWhite
        Next
    Next
    GridOA.Rows = 10
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOA.TextMatrix(4, 2) = mRs.Fields(1)
                GridOA.TextMatrix(4, 3) = mRs.Fields(2)
                GridOA.TextMatrix(4, 4) = mRs.Fields(3)
                GridOA.TextMatrix(4, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOA.TextMatrix(5, 2) = Val(GridOA.TextMatrix(5, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(5, 3) = Val(GridOA.TextMatrix(5, 3)) + mRs.Fields(2)
                GridOA.TextMatrix(5, 4) = Val(GridOA.TextMatrix(5, 4)) + mRs.Fields(3)
                GridOA.TextMatrix(5, 5) = Val(GridOA.TextMatrix(5, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridOA.TextMatrix(6, 2) = Val(GridOA.TextMatrix(6, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(6, 3) = Val(GridOA.TextMatrix(6, 3)) + mRs.Fields(2)
                GridOA.TextMatrix(6, 4) = Val(GridOA.TextMatrix(6, 4)) + mRs.Fields(3)
                GridOA.TextMatrix(6, 5) = Val(GridOA.TextMatrix(6, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSEST" Or mRs.Fields(0) = "SSSET" Then
                GridOA.TextMatrix(7, 2) = Val(GridOA.TextMatrix(7, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(7, 3) = Val(GridOA.TextMatrix(7, 3)) + Val(mRs.Fields(2))
                GridOA.TextMatrix(7, 4) = Val(GridOA.TextMatrix(7, 4)) + Val(mRs.Fields(3))
                GridOA.TextMatrix(7, 5) = Val(GridOA.TextMatrix(7, 5)) + Val(mRs.Fields(4))
             ElseIf mRs.Fields(0) = "SSWET" Then
                GridOA.TextMatrix(8, 2) = Val(GridOA.TextMatrix(8, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(8, 3) = Val(GridOA.TextMatrix(8, 3)) + Val(mRs.Fields(2))
                GridOA.TextMatrix(8, 4) = Val(GridOA.TextMatrix(8, 4)) + Val(mRs.Fields(3))
                GridOA.TextMatrix(8, 5) = Val(GridOA.TextMatrix(8, 5)) + Val(mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Or mRs.Fields(0) = "SSWST" Then
                GridOA.TextMatrix(9, 2) = Val(GridOA.TextMatrix(9, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(9, 3) = Val(GridOA.TextMatrix(9, 3)) + Val(mRs.Fields(2))
                GridOA.TextMatrix(9, 4) = Val(GridOA.TextMatrix(9, 4)) + Val(mRs.Fields(3))
                GridOA.TextMatrix(9, 5) = Val(GridOA.TextMatrix(9, 5)) + Val(mRs.Fields(4))
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    GridOA.TextMatrix(9, 1) = "WELDED"
    GridOA.TextMatrix(8, 1) = "E.P. WELDED"
    GridOA.TextMatrix(4, 1) = "SSPS"
    GridOA.TextMatrix(7, 1) = "E.P. SEAMLESS"
    GridOA.TextMatrix(6, 1) = "SSBS"
    GridOA.TextMatrix(5, 1) = "SSTS & SSUS"
    
    GridOA.Rows = GridOA.Rows + 1
    x = 10
    'Added Flanges
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And   Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' And Code Like 'SSFC%'  And Branch = 'HO'  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "FLANGES"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(x, 1) = "FLANGES"
    End If
    mRs.Close
    
    '10 export
    GridOA.Rows = GridOA.Rows + 1
    x = GridOA.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp10.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And   Cancflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "'   "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "10"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "10"
    End If
    mRs.Close
    '11 export
    GridOA.Rows = GridOA.Rows + 1
    x = GridOA.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp11.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And   Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "11"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "11"
    End If
    mRs.Close
    '20 export
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp20.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty2*Unitrate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty2*Unitrate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And   Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'   And Code in (Select code from itemmaster Where GRP in ( '100573'))  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "20"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "20"
    End If
    mRs.Close
    '24 export
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp24.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty2*Unitrate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty2*Unitrate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And   Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'     And Code in (Select code from itemmaster Where GRP in ( '100573'))  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "24"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "24"
    End If
    mRs.Close
    '40 export
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp40.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And   Cancflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "40"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "40"
    End If
    mRs.Close
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp42.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "42"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "42"
    End If
    mRs.Close
    '44
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp44.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "44"
                'GridOA.TextMatrix(12, 1) = "43"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "44"
    End If
    mRs.Close
    '60
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp60.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "60"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "60"
    End If
    mRs.Close
    '61
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp61.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "61"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "61"
    End If
    mRs.Close
    '70
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp70.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "70"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "70"
    End If
    mRs.Close
    '71
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp71.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "71"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "71"
    End If
    mRs.Close
    '72
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp72.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "72"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "72"
    End If
    mRs.Close
    '73
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp73.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "73"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "73"
    End If
    mRs.Close
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    'Srinox
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'  and party = '079114319' And  Branch = 'HO' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "Srinox "
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "Srinox"
    End If
    mRs.Close
    '32
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.XOD,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ," _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty, " _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt " _
    & " Into TmpTableOD From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' and  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') group By xOd "
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select Sum(Qty) as Qty,Sum(Value) as Value,Sum(CurrmnthQty) as CurrmnthQty, Sum(CurrmnthAmt) as CurrmnthAmt From TmpTableOd  Where isnull(cast(xod as money),0) <=32.00   "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "32 & Below"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "32 & Below"
    End If
    mRs.Close
    i = i + 1
    '61
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.XOD,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ," _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty, " _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt " _
    & " Into TmpTableOD From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' and  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') group By xOd "
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select Sum(Qty) as Qty,Sum(Value) as Value,Sum(CurrmnthQty) as CurrmnthQty, Sum(CurrmnthAmt) as CurrmnthAmt From TmpTableOd  Where isnull(cast(xod as money),0) <=61.00   "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    x = x + 1
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(x, 1) = "61 & Below"
                GridOA.TextMatrix(x, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(x, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(x, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(x, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(x, 1) = "61 & Below"
    End If
    mRs.Close
   
End Function
Private Function getOADOM()
    Dim mRs As New ADODB.Recordset
    Dim mOatype As String
    mOatype = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    GridDom.Cols = 6
    GridDom.Rows = 4
    GridDom.FixedRows = 3
    GridDom.Col = 0
    GridDom.Row = 0
    GridDom.CellFontBold = True
    GridDom.CellFontSize = 11
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontName = "Tahoma"
    GridDom.CellFontUnderline = True
    GridDom.ColWidth(0) = 1600
    GridDom.RowHeight(0) = 450
    For i = 1 To 3
        GridDom.Col = i
        GridDom.Row = 0
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
    Next
    GridDom.TextMatrix(0, 1) = "CURRENT YEAR"
    GridDom.TextMatrix(0, 2) = "CURRENT YEAR"
    GridDom.TextMatrix(0, 3) = "CURRENT YEAR"
    GridDom.Col = 2
    GridDom.Row = 0
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontBold = True
    GridDom.MergeCells = flexMergeFree
    GridDom.MergeRow(0) = True
    
    GridDom.TextMatrix(1, 1) = " "
    GridDom.TextMatrix(1, 2) = "Qty"
    GridDom.TextMatrix(1, 3) = "Value"
    GridDom.TextMatrix(1, 4) = "Qty"
    GridDom.TextMatrix(1, 5) = "Value"
    GridDom.TextMatrix(0, 4) = "CURRENT MONTH"
    GridDom.TextMatrix(0, 5) = "CURRENT MONTH"
    GridDom.Col = 4
    GridDom.Row = 0
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontBold = True
    GridDom.MergeCells = flexMergeFree
    GridDom.MergeRow(0) = True
    For i = 3 To 4
        GridDom.Col = i
        GridDom.Row = 0
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
    Next
    For i = 1 To GridDom.Cols - 1
        GridDom.Col = i
        GridDom.Row = 1
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 8
        GridDom.CellForeColor = vbBlack
    Next
    For i = 0 To 1
        GridDom.Row = i
        GridDom.Col = 0
        GridDom.CellBackColor = vbWhite
        GridDom.Col = 1
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 2
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 3
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 4
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 5
        GridDom.CellBackColor = &HC0FFC0
    Next
    
    GridDom.FixedRows = 1
    GridDom.GridLinesFixed = flexGridNone
    
    GridDom.Rows = 5
    GridDom.TextMatrix(2, 1) = "DOMESTIC "
    GridDom.TextMatrix(2, 2) = "DOMESTIC "
    GridDom.TextMatrix(2, 3) = "DOMESTIC "
    GridDom.TextMatrix(2, 4) = "DOMESTIC "
    GridDom.TextMatrix(2, 5) = "DOMESTIC "
    GridDom.TextMatrix(2, 0) = "-"
    GridDom.MergeRow(2) = True
    'Dim n As Integer
    For n = 1 To 5
        GridDom.Col = n
        GridDom.Row = 2
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
        GridDom.CellBackColor = vbGreen
    Next
    
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') And  Branch = 'HO' "
    i = 3
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridDom.TextMatrix(i, 1) = "TOTAL"
            GridDom.Row = i
            GridDom.Col = 1
            GridDom.CellBackColor = &H8000000F
            GridDom.CellFontBold = True
            GridDom.Row = i
            GridDom.Col = 2
            GridDom.CellBackColor = &H8000000F
            GridDom.CellFontBold = True
            GridDom.Row = i
            GridDom.Col = 3
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.Row = i
            GridDom.Col = 4
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.Row = i
            GridDom.Col = 5
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridDom.Rows = 10
   ' i = i + 1
    
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') And  Branch = 'HO' Group by code Order By Code"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridDom.TextMatrix(4, 2) = mRs.Fields(1)
                GridDom.TextMatrix(4, 3) = mRs.Fields(2)
                GridDom.TextMatrix(4, 4) = mRs.Fields(3)
                GridDom.TextMatrix(4, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridDom.TextMatrix(5, 2) = Val(GridDom.TextMatrix(5, 2)) + Val(mRs.Fields(1))
                GridDom.TextMatrix(5, 3) = Val(GridDom.TextMatrix(5, 3)) + mRs.Fields(2)
                GridDom.TextMatrix(5, 4) = Val(GridDom.TextMatrix(5, 4)) + mRs.Fields(3)
                GridDom.TextMatrix(5, 5) = Val(GridDom.TextMatrix(5, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridDom.TextMatrix(6, 2) = Val(GridDom.TextMatrix(6, 2)) + Val(mRs.Fields(1))
                GridDom.TextMatrix(6, 3) = Val(GridDom.TextMatrix(6, 3)) + mRs.Fields(2)
                GridDom.TextMatrix(6, 4) = Val(GridDom.TextMatrix(6, 4)) + mRs.Fields(3)
                GridDom.TextMatrix(6, 5) = Val(GridDom.TextMatrix(6, 5)) + mRs.Fields(4)
             ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSSET" Or mRs.Fields(0) = "SSEST" Then
                GridDom.TextMatrix(7, 2) = Val(GridDom.TextMatrix(7, 2)) + Val(mRs.Fields(1))
                GridDom.TextMatrix(7, 3) = Val(GridDom.TextMatrix(7, 3)) + Val(mRs.Fields(2))
                GridDom.TextMatrix(7, 4) = Val(GridDom.TextMatrix(7, 4)) + Val(mRs.Fields(3))
                GridDom.TextMatrix(7, 5) = Val(GridDom.TextMatrix(7, 5)) + Val(mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSWET" Then
                GridDom.TextMatrix(8, 2) = Val(GridDom.TextMatrix(8, 2)) + Val(mRs.Fields(1))
                GridDom.TextMatrix(8, 3) = Val(GridDom.TextMatrix(8, 3)) + Val(mRs.Fields(2))
                GridDom.TextMatrix(8, 4) = Val(GridDom.TextMatrix(8, 4)) + Val(mRs.Fields(3))
                GridDom.TextMatrix(8, 5) = Val(GridDom.TextMatrix(8, 5)) + Val(mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Or mRs.Fields(0) = "SSWST" Then
                GridDom.TextMatrix(9, 2) = Val(GridDom.TextMatrix(9, 2)) + Val(mRs.Fields(1))
                GridDom.TextMatrix(9, 3) = Val(GridDom.TextMatrix(9, 3)) + Val(mRs.Fields(2))
                GridDom.TextMatrix(9, 4) = Val(GridDom.TextMatrix(9, 4)) + Val(mRs.Fields(3))
                GridDom.TextMatrix(9, 5) = Val(GridDom.TextMatrix(9, 5)) + Val(mRs.Fields(4))
           End If
           mRs.MoveNext
        Loop
    End If
    mRs.Close
         GridDom.TextMatrix(4, 1) = "SSPS"
         GridDom.TextMatrix(5, 1) = "SSTS & SSUS"
         GridDom.TextMatrix(6, 1) = "SSBS"
         GridDom.TextMatrix(7, 1) = "E.P. SEAMLESS"
         GridDom.TextMatrix(8, 1) = "E.P. WELDED"
         GridDom.TextMatrix(9, 1) = "WELDED"
    
    GridDom.Rows = GridDom.Rows + 1
    i = GridDom.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And  Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' And Code Like 'SSFC%' And  Branch = 'HO'  "
    GridDom.Rows = GridDom.Rows + 1
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "FLANGES"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridDom.TextMatrix(i, 1) = "FLANGES"
    End If
    mRs.Close
    
    '10 dom
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom10.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And  Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'   "
    'GridDom.Rows = GridDom.Rows + 1
    i = GridDom.Rows - 1
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "10"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridDom.TextMatrix(i, 1) = "10"
    End If
    mRs.Close
    '11
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom11.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And  Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    GridDom.Rows = GridDom.Rows + 1
    i = GridDom.Rows - 1
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "11"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "11"
    End If
    mRs.Close
    
    '20 dom
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom20.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty2*Unitrate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty2*Unitrate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And  Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'  And Branch = 'HO' And Code in (Select code from itemmaster Where GRP in ( '100573')) "
    GridDom.Rows = GridDom.Rows + 1
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "20"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "20"
    End If
    mRs.Close
    '24 dom
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom24.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty2*Unitrate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty2*Unitrate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And  Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'  And Branch = 'HO' And Code in (Select code from itemmaster Where GRP in ( '100573')) "
    GridDom.Rows = GridDom.Rows + 1
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "24"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "24"
    End If
    mRs.Close
    
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom40.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + ")) And  Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'  "
   ' GridDom.Rows = GridDom.Rows + 1
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "40"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "40"
    End If
    mRs.Close
    
    '42
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom42.inf")
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "42"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridDom.TextMatrix(i, 1) = "42"
    End If
    mRs.Close
    
    '44
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom44.inf")
    i = i + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridDom.Rows = GridDom.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "44"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "44"
    End If
    mRs.Close
    
    '60
    GridDom.Rows = GridDom.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom60.inf")
    i = i + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "60"
                'GridDOM.TextMatrix(12, 1) = "43"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "60"
    End If
    mRs.Close
    
    '61
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom61.inf")
    GridDom.Rows = GridDom.Rows + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "61"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "61"
    End If
    mRs.Close
    
    '70
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom70.inf")
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "70"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "70"
    End If
    mRs.Close
    '71
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom71.inf")
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "71"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "71"
    End If
    mRs.Close
    '72
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom72.inf")
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "72"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "72"
    End If
    mRs.Close
    '73
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom73.inf")
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "73"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "73"
    End If
    mRs.Close
    
    
    'Srinox
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))  And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' and Party  ='079114319'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridDom.Rows = GridDom.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "Srinox"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "Srinox"
    End If
    mRs.Close
    '32
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.XOD,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ," _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty, " _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt " _
    & " Into TmpTableOD From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') group By xOd "
    
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select Sum(Qty) as Qty,Sum(Value) as Value,Sum(CurrmnthQty) as CurrmnthQty, Sum(CurrmnthAmt) as CurrmnthAmt From TmpTableOd  Where isnull(cast(xod as money),0) <=32.00   "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "32 & Below"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "32 & Below"
    End If
    mRs.Close
    '61
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.XOD,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ," _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty, " _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt " _
    & " Into TmpTableOD From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOatype + "))   And Cancflag =0 And  Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSMP','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW','SSWST') group By xOd "
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select Sum(Qty) as Qty,Sum(Value) as Value,Sum(CurrmnthQty) as CurrmnthQty, Sum(CurrmnthAmt) as CurrmnthAmt From TmpTableOd  Where isnull(cast(xod as money),0) <=61.00   "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "61 & Below"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridDom.TextMatrix(i, 1) = "61 & Below"
    End If
    mRs.Close
    
    m = 0
    For n = 1 To GridDom.Cols - 1
        GridDom.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridDom.Width = m
    m = 0
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridDom.Height = GridDom.Rows * 500
    GridDom.Top = 0
    GridDom.ColWidth(0) = 0
    'GridOA.Rows = 28
    GridOA.Width = m
    GridOA.Height = GridOA.Rows * 500
    GridOA.Top = 0
    Gridsales.Top = 0
    GridOA.Left = CmdOABook.Width + 250
    GridOA.ColWidth(0) = 0
    GridDom.Left = GridOA.Width + CmdOABook.Width + 800
    Gridsales.Height = Gridsales.Rows * 450
    'Gridsales.FixedRows = 1
    GridOA.Gridlines = flexGridFlat
    Gridsales.Gridlines = flexGridFlat
    GridOAProd.Visible = False
    Gridsales.Left = GridDom.Width + GridOA.Width + CmdOABook.Width + 1500
    'GridSales.Left = 0
   ' GridDom.Rows = GridDom.Rows - 1
   ' Gridsales.Rows = Gridsales.Rows - 1
    GetFittingBooking
End Function
Private Function GetFittingBooking()
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Dim mOatype As String
    GridFittings.Rows = 3
    GridFittings.Cols = 7
    GridFittings.ColWidth(0) = 0
    GridFittings.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    
    GridFittings.TextMatrix(0, 4) = "CURRENT MONTH FITTINGS"
    GridFittings.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    GridFittings.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    GridFittings.Col = 1
    GridFittings.Row = 0
    GridFittings.CellForeColor = vbBlack
    GridFittings.CellFontBold = True
    GridFittings.CellAlignment = vbCenter
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(0) = True
    For i = 1 To 6
        GridFittings.Col = i
        GridFittings.Row = 0
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
    Next
    GridFittings.TextMatrix(1, 1) = "Qty (Kgs)"
    GridFittings.TextMatrix(1, 2) = "Qty (Pcs)"
    GridFittings.TextMatrix(1, 3) = "Value"
    GridFittings.TextMatrix(1, 4) = "Qty (Kgs)"
    GridFittings.TextMatrix(1, 5) = "Qty (Pcs)"
    GridFittings.TextMatrix(1, 6) = "Value"
    For i = 1 To 6
        GridFittings.Col = i
        GridFittings.Row = 1
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
        GridFittings.CellBackColor = &HC0FFC0
    Next
    GridFittings.TextMatrix(2, 1) = "Domestic & Export"
    GridFittings.TextMatrix(2, 2) = "Domestic & Export"
    GridFittings.TextMatrix(2, 3) = "Domestic & Export"
    GridFittings.TextMatrix(2, 4) = "Domestic & Export"
    GridFittings.TextMatrix(2, 5) = "Domestic & Export"
    GridFittings.TextMatrix(2, 6) = "Domestic & Export"
    For i = 1 To 6
        GridFittings.Col = i
        GridFittings.Row = 2
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
        GridFittings.CellBackColor = vbGreen
    Next
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(2) = True
    i = 3
    GridFittings.Rows = 4
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittings.inf")
    
    mStr = "Select 'Fittings Booking' ,Round(Sum((Qty)),0) as [Qty (Kgs)],Round(Sum((Qty2)),0) as [Qty2 (Pcs)]," _
        & " Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as [CMonth (Kgs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty2) Else 0 End),0) as [CMonth (Pcs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt " _
        & " from Ordersstk  Where SubType = 'OS' And Type in (" + mOatype + ") and Branch = 'HO' And Yearcode = '" + mYearCode + "' " _
        & " And  cancflag = 0 And Subtype = 'OS' And Ordersstk.Code in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573'))"
    
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridFittings.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridFittings.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridFittings.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridFittings.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridFittings.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridFittings.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridFittings.Rows = GridFittings.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridFittings.ColWidth(6) = 1000
    GridFittings.ColWidth(1) = 1000
    GridFittings.ColWidth(2) = 1000
    GridFittings.ColWidth(3) = 1000
    GridFittings.ColWidth(4) = 1000
    GridFittings.ColWidth(5) = 1000
    
    GridFittings.Width = 6 * 1100 + (100)
    
    GridFittings.Visible = True
    Dim m As Integer
    m = 0
    GridFittings.Rows = GridFittings.Rows - 1
    GridFittings.Height = (GridFittings.Rows) * 500
    GridFittings.Left = Gridsales.Left
    GridFittings.Top = GridDom.Height - 2500
    
    'Domestic
    Grid.Rows = 3
    Grid.Cols = 7
    Grid.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    
    Grid.TextMatrix(0, 4) = "CURRENT MONTH FITTINGS"
    Grid.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    Grid.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    Grid.Col = 1
    Grid.Row = 0
    Grid.CellForeColor = vbBlack
    Grid.CellBackColor = &HC0FFC0
    Grid.Col = 2
    Grid.Row = 0
    Grid.CellForeColor = vbBlack
    Grid.CellBackColor = &HC0FFC0
    Grid.Col = 3
    Grid.Row = 0
    Grid.CellForeColor = vbBlack
    Grid.CellBackColor = &HC0FFC0
    
    Grid.CellFontBold = True
    Grid.CellAlignment = vbCenter
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(0) = True
    For i = 1 To 6
        Grid.Col = i
        Grid.Row = 0
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
    Next
    Grid.TextMatrix(1, 1) = "Qty (Kgs)"
    Grid.TextMatrix(1, 2) = "Qty (Pcs)"
    Grid.TextMatrix(1, 3) = "Value"
    Grid.TextMatrix(1, 4) = "Qty (Kgs)"
    Grid.TextMatrix(1, 5) = "Qty (Pcs)"
    Grid.TextMatrix(1, 6) = "Value"
    For i = 1 To 6
        Grid.Col = i
        Grid.Row = 1
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = &HC0FFC0
    Next
    
    i = 2
    Grid.TextMatrix(i, 1) = "Domestic"
    Grid.TextMatrix(i, 2) = "Domestic"
    Grid.TextMatrix(i, 3) = "Domestic"
    Grid.TextMatrix(i, 4) = "Domestic"
    Grid.TextMatrix(i, 5) = "Domestic"
    Grid.TextMatrix(i, 6) = "Domestic"
    Dim x As Integer
    For x = 1 To 6
        Grid.Col = x
        Grid.Row = i
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = vbGreen
    Next
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(i) = True
    
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsDom.inf")
    
    mStr = "Select 'Fittings Booking' ,Round(Sum((Qty)),0) as [Qty (Kgs)],Round(Sum((Qty2)),0) as [Qty2 (Pcs)]," _
        & " Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as [CMonth (Kgs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty2) Else 0 End),0) as [CMonth (Pcs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt " _
        & " from Ordersstk  Where SubType = 'OS' And Type in (" + mOatype + ") and Branch = 'HO' And Yearcode = '" + mYearCode + "' " _
        & " And cancflag = 0 And Subtype = 'OS' And Ordersstk.Code in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573'))"
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Grid.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Grid.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Grid.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Grid.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Grid.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Grid.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Grid.Rows = Grid.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    Grid.Visible = True
    Grid.Top = GridFittings.Top
    Grid.Left = GridDom.Left
    Grid.ColWidth(6) = 1000
    Grid.ColWidth(1) = 1000
    Grid.ColWidth(2) = 1000
    Grid.ColWidth(3) = 1000
    Grid.ColWidth(4) = 1000
    Grid.ColWidth(5) = 1000
    Grid.Width = 6 * 1200 + (100)
    Grid.Visible = True
    Grid.ColWidth(0) = 0
    Grid.Rows = Grid.Rows - 1
    Grid.Height = (Grid.Rows) * 500
    GridOA.Rows = GridOA.Rows - 1
    GridOA.Height = GridDom.Height
    GridOA.Width = GridOA.Width + 500
    
    'EXPORT
    GridPO.Rows = 3
    GridPO.Cols = 7
    GridPO.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    
    GridPO.TextMatrix(0, 4) = "CURRENT MONTH FITTINGS"
    GridPO.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    GridPO.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    GridPO.Col = 1
    GridPO.Row = 0
    GridPO.CellForeColor = vbBlack
    GridPO.CellFontBold = True
    GridPO.CellAlignment = vbCenter
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(0) = True
    For i = 1 To 6
        GridPO.Col = i
        GridPO.Row = 0
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
    Next
    GridPO.TextMatrix(1, 1) = "Qty (Kgs)"
    GridPO.TextMatrix(1, 2) = "Qty (Pcs)"
    GridPO.TextMatrix(1, 3) = "Value"
    GridPO.TextMatrix(1, 4) = "Qty (Kgs)"
    GridPO.TextMatrix(1, 5) = "Qty (Pcs)"
    GridPO.TextMatrix(1, 6) = "Value"
    For i = 1 To 6
        GridPO.Col = i
        GridPO.Row = 1
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = &HC0FFC0
    Next
    
    i = 2
    GridPO.ColWidth(0) = 0
    GridPO.TextMatrix(i, 1) = "Export"
    GridPO.TextMatrix(i, 2) = "Export"
    GridPO.TextMatrix(i, 3) = "Export"
    GridPO.TextMatrix(i, 4) = "Export"
    GridPO.TextMatrix(i, 5) = "Export"
    GridPO.TextMatrix(i, 6) = "Export"
    'Dim x As Integer
    For x = 1 To 6
        GridPO.Col = x
        GridPO.Row = i
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = vbGreen
    Next
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(i) = True
    
    i = i + 1
    GridPO.Rows = GridPO.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsExp.inf")
    
    mStr = "Select 'Fittings Booking' ,Round(Sum((Qty)),0) as [Qty (Kgs)],Round(Sum((Qty2)),0) as [Qty2 (Pcs)]," _
        & " Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as [CMonth (Kgs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty2) Else 0 End),0) as [CMonth (Pcs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt " _
        & " from Ordersstk  Where SubType = 'OS' And Type in (" + mOatype + ") and Branch = 'HO' And Yearcode = '" + mYearCode + "' " _
        & " And  cancflag = 0 And Subtype = 'OS' And Ordersstk.Code in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573'))"
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridPO.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridPO.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridPO.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridPO.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridPO.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridPO.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridPO.Rows = GridPO.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    'GridPO.Height = GridOA.Height + 500
    GridPO.Left = GridOA.Left
   ' GridPO.Top = GridDom.Height - 2500
    GridPO.Rows = GridPO.Rows - 1
    GridPO.Height = (Grid.Rows) * 500
 
    GridPO.Visible = True
    GridDom.Height = GridOA.Height
    
    
    
    For n = 1 To GridPO.Cols - 1
        GridPO.ColWidth(n) = 1200
        Grid.ColWidth(n) = 1200
        GridFittings.ColWidth(n) = 1200
    Next
    GridPO.Width = 6 * 1250
    Grid.Width = GridPO.Width
    GridFittings.Width = Grid.Width
    GridFittings.Height = (GridFittings.Rows) * 500
    Grid.Height = GridFittings.Height
    GridPO.Height = GridFittings.Height
    Gridsales.GridLinesFixed = flexGridInset
    GridDom.GridLinesFixed = flexGridInset
    GridOA.GridLinesFixed = flexGridInset
    
    'GridPO.Top = 100
    'GridPO.Left = CmdOABook.Width
    'GridSales.Height = GridOA.Height
    'getwidthOA
    'getRowh
    
    
'    GridDom.GridLinesFixed = flexGridNone
'    GridFittings.GridLinesFixed = flexGridNone
'    GridSales.GridLinesFixed = flexGridNone
'    GridOA.GridLinesFixed = flexGridNone
'    Grid.GridLinesFixed = flexGridNone
'    GridPO.GridLinesFixed = flexGridNone
'
'    GridDom.FixedRows = 1
'    Grid.FixedRows = 1
'    GridOA.FixedRows = 1
'    GridSales.FixedRows = 1
'    GridFittings.FixedRows = 1
'    GridPO.FixedRows = 1
End Function

Private Function GetFittingBookingPO()
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Dim mOatype As String
    GridFittings.Rows = 3
    GridFittings.Cols = 8
    GridFittings.ColWidth(0) = 0
    GridFittings.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 4) = "CURRENT YEAR FITTINGS"
    
    GridFittings.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    GridFittings.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    GridFittings.TextMatrix(0, 7) = "CURRENT MONTH FITTINGS"
    GridFittings.Col = 1
    GridFittings.Row = 0
    GridFittings.CellForeColor = vbBlack
    GridFittings.CellFontBold = True
    GridFittings.CellAlignment = vbCenter
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(0) = True
    For i = 1 To 7
        GridFittings.Col = i
        GridFittings.Row = 0
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
    Next
    GridFittings.TextMatrix(1, 2) = "Qty (Kgs)"
    GridFittings.TextMatrix(1, 3) = "Qty (Pcs)"
    GridFittings.TextMatrix(1, 4) = "Value"
    
    GridFittings.TextMatrix(1, 5) = "Qty (Kgs)"
    GridFittings.TextMatrix(1, 6) = "Qty (Pcs)"
    GridFittings.TextMatrix(1, 7) = "Value"
    For i = 1 To 7
        GridFittings.Col = i
        GridFittings.Row = 1
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
        GridFittings.CellBackColor = &HC0FFC0
    Next
    GridFittings.TextMatrix(2, 7) = "Domestic & Import"
    GridFittings.TextMatrix(2, 1) = "Domestic & Import"
    GridFittings.TextMatrix(2, 2) = "Domestic & Import"
    GridFittings.TextMatrix(2, 3) = "Domestic & Import"
    GridFittings.TextMatrix(2, 4) = "Domestic & Import"
    GridFittings.TextMatrix(2, 5) = "Domestic & Import"
    GridFittings.TextMatrix(2, 6) = "Domestic & Import"
    For i = 1 To 7
        GridFittings.Col = i
        GridFittings.Row = 2
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
        GridFittings.CellBackColor = vbGreen
    Next
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(2) = True
    i = 3
    GridFittings.Rows = 4
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittings.inf")
    
    mStr = "Select Case When Itemmaster.GRP ='100573' then 'Fittings' Else 'Flanges' End as Descr ,Round(Sum((Qty)),0) as [Qty (Kgs)],Round(Sum((Qty2)),0) as [Qty2 (Pcs)]," _
        & " Round(Sum(Ordersstk.Qty*Unitrate),0) as Amt, " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as [CMonth (Kgs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty2) Else 0 End),0) as [CMonth (Pcs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*Unitrate) Else 0 End),0) as CurrMonamt " _
        & " from Ordersstk Inner JOin Itemmaster On Itemmaster.code = Ordersstk.code Where SubType = 'OP' And Type in (" + mOatype + ") and Branch = 'HO' And Yearcode = '" + mYearCode + "' " _
        & " And Closeflag=0 and cancflag = 0 And Subtype = 'OP' And Ordersstk.Code in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573')) Group By Itemmaster.GRP "
    
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridFittings.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(0)) = True, "", mRs.Fields(0))
            GridFittings.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridFittings.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridFittings.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridFittings.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridFittings.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridFittings.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridFittings.Rows = GridFittings.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridFittings.ColWidth(6) = 1400
    GridFittings.ColWidth(1) = 1400
    GridFittings.ColWidth(2) = 1400
    GridFittings.ColWidth(3) = 1400
    GridFittings.ColWidth(4) = 1400
    GridFittings.ColWidth(5) = 1400
    GridFittings.ColWidth(7) = 1400
    GridFittings.Width = 7 * 1400 + (100)
    
    GridFittings.Visible = True
    Dim m As Integer
    m = 0
    GridFittings.Rows = GridFittings.Rows - 1
    GridFittings.Height = (GridFittings.Rows) * 500
    GridFittings.Left = Gridsales.Left
    GridFittings.Top = GridDom.Height - 2500
    
    'Domestic
    Grid.Rows = 3
    Grid.Cols = 8
    Grid.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    
    Grid.TextMatrix(0, 4) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    Grid.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    Grid.TextMatrix(0, 7) = "CURRENT MONTH FITTINGS"
    
    Grid.Col = 1
    Grid.Row = 0
    Grid.CellForeColor = vbBlack
    Grid.CellBackColor = &HC0FFC0
    Grid.Col = 2
    Grid.Row = 0
    Grid.CellForeColor = vbBlack
    Grid.CellBackColor = &HC0FFC0
    Grid.Col = 3
    Grid.Row = 0
    Grid.CellForeColor = vbBlack
    Grid.CellBackColor = &HC0FFC0
    
    Grid.CellFontBold = True
    Grid.CellAlignment = vbCenter
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(0) = True
    For i = 1 To 7
        Grid.Col = i
        Grid.Row = 0
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
    Next
    Grid.TextMatrix(1, 2) = "Qty (Kgs)"
    Grid.TextMatrix(1, 3) = "Qty (Pcs)"
    Grid.TextMatrix(1, 4) = "Value"
    Grid.TextMatrix(1, 5) = "Qty (Kgs)"
    Grid.TextMatrix(1, 6) = "Qty (Pcs)"
    Grid.TextMatrix(1, 7) = "Value"
    For i = 1 To 7
        Grid.Col = i
        Grid.Row = 1
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = &HC0FFC0
    Next
    
    i = 2
    Grid.TextMatrix(i, 1) = "Domestic"
    Grid.TextMatrix(i, 2) = "Domestic"
    Grid.TextMatrix(i, 3) = "Domestic"
    Grid.TextMatrix(i, 4) = "Domestic"
    Grid.TextMatrix(i, 5) = "Domestic"
    Grid.TextMatrix(i, 6) = "Domestic"
    Grid.TextMatrix(i, 7) = "Domestic"
    Dim x As Integer
    For x = 1 To 7
        Grid.Col = x
        Grid.Row = i
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = vbGreen
    Next
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(i) = True
    
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsDom.inf")
    
    mStr = "Select Case When Itemmaster.GRP ='100573' then 'Fittings' Else 'Flanges' End as Descr ,Round(Sum((Qty)),0) as [Qty (Kgs)],Round(Sum((Qty2)),0) as [Qty2 (Pcs)]," _
        & " Round(Sum(Ordersstk.Qty*Unitrate),0) as Amt, " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as [CMonth (Kgs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty2) Else 0 End),0) as [CMonth (Pcs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*Unitrate) Else 0 End),0) as CurrMonamt " _
        & " from Ordersstk  Inner JOin Itemmaster On Itemmaster.code = Ordersstk.code  Where SubType = 'OP' And Type in (" + mOatype + ") and Branch = 'HO' And Yearcode = '" + mYearCode + "' " _
        & " And Closeflag=0 and cancflag = 0 And Subtype = 'OP' And Ordersstk.Code in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573')) Group By Itemmaster.GRP"
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Grid.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(0)) = True, "", mRs.Fields(0))
            Grid.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Grid.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Grid.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Grid.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Grid.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Grid.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Grid.Rows = Grid.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    Grid.Visible = True
    Grid.Top = GridFittings.Top
    Grid.Left = GridDom.Left
    Grid.ColWidth(6) = 1410
    Grid.ColWidth(1) = 1410
    Grid.ColWidth(2) = 1410
    Grid.ColWidth(3) = 1410
    Grid.ColWidth(4) = 1410
    Grid.ColWidth(5) = 1410
    Grid.ColWidth(7) = 1410
    Grid.Width = 7 * 1410 + (100)
    Grid.Visible = True
    Grid.ColWidth(0) = 0
    Grid.Rows = Grid.Rows - 1
    Grid.Height = (Grid.Rows) * 500
    'GridOA.Rows = GridOA.Rows - 1
    GridOA.Height = Gridsales.Height
    GridOA.Width = GridOA.Width + 500
    
    'EXPORT
    GridPO.Rows = 3
    GridPO.Cols = 8
    GridPO.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 7) = "CURRENT MONTH FITTINGS"
    GridPO.TextMatrix(0, 4) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    GridPO.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    GridPO.Col = 1
    GridPO.Row = 0
    GridPO.CellForeColor = vbBlack
    GridPO.CellFontBold = True
    GridPO.CellAlignment = vbCenter
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(0) = True
    For i = 1 To 7
        GridPO.Col = i
        GridPO.Row = 0
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
    Next
    GridPO.TextMatrix(1, 2) = "Qty (Kgs)"
    GridPO.TextMatrix(1, 3) = "Qty (Pcs)"
    GridPO.TextMatrix(1, 4) = "Value"
    GridPO.TextMatrix(1, 5) = "Qty (Kgs)"
    GridPO.TextMatrix(1, 6) = "Qty (Pcs)"
    GridPO.TextMatrix(1, 7) = "Value"
    For i = 1 To 7
        GridPO.Col = i
        GridPO.Row = 1
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = &HC0FFC0
    Next
    
    i = 2
    GridPO.ColWidth(0) = 0
    GridPO.TextMatrix(i, 7) = "Import"
    GridPO.TextMatrix(i, 1) = "Import"
    GridPO.TextMatrix(i, 2) = "Import"
    GridPO.TextMatrix(i, 3) = "Import"
    GridPO.TextMatrix(i, 4) = "Import"
    GridPO.TextMatrix(i, 5) = "Import"
    GridPO.TextMatrix(i, 6) = "Import"
    'Dim x As Integer
    For x = 1 To 7
        GridPO.Col = x
        GridPO.Row = i
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = vbGreen
    Next
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(i) = True
    
    i = i + 1
    GridPO.Rows = GridPO.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsExp.inf")
    
    mStr = "Select Case When Itemmaster.GRP ='100573' then 'Fittings' Else 'Flanges' End as Descr,Round(Sum((Qty)),0) as [Qty (Kgs)],Round(Sum((Qty2)),0) as [Qty2 (Pcs)]," _
        & " Round(Sum(Ordersstk.Qty*Unitrate),0) as Amt, " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as [CMonth (Kgs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty2) Else 0 End),0) as [CMonth (Pcs)], " _
        & " Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*Unitrate) Else 0 End),0) as CurrMonamt " _
        & " from Ordersstk  Inner JOin Itemmaster On Itemmaster.code = Ordersstk.code  Where SubType = 'OP' And Type in (" + mOatype + ") and Branch = 'HO' And Yearcode = '" + mYearCode + "' " _
        & " And Closeflag=0 and cancflag = 0 And Subtype = 'OP' And Ordersstk.Code in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573')) Group By Itemmaster.GRP "
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridPO.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(0)) = True, "", mRs.Fields(0))
            GridPO.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridPO.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridPO.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridPO.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridPO.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridPO.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridPO.Rows = GridPO.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    'GridPO.Height = GridOA.Height + 500
    GridPO.Left = GridOA.Left
    
    
    Grid.Top = GridPO.Top
    GridPO.Rows = GridPO.Rows - 1
    GridPO.Height = (Grid.Rows) * 500
    GridPO.ColWidth(6) = 1300
    GridPO.ColWidth(0) = 0
    GridPO.ColWidth(1) = 1300
    GridPO.ColWidth(2) = 1300
    GridPO.ColWidth(3) = 1300
    GridPO.ColWidth(4) = 1300
    GridPO.ColWidth(5) = 1300
    GridPO.ColWidth(7) = 1300
    GridPO.Width = 7 * 1350 + (100)
    GridPO.Visible = True
    Grid.Visible = True
    GridFittings.Visible = True
    
    'GridDom.Rows = GridDom.Rows - 2
    GridDom.Height = GridOA.Height
    
    
    GridFittings.Width = 7 * 1260
    GridPO.Width = GridFittings.Width
    Grid.Width = GridFittings.Width
    
    'Gridsales.Width = GridPO.Width
    'GridOA.Width = Gridsales.Width
    'GridDom.Width = Gridsales.Width
    GridPO.Left = GridOA.Left
    Grid.Left = GridDom.Left
    GridFittings.Top = Gridsales.Height + 500
    GridPO.Top = GridFittings.Top
    Grid.Top = GridPO.Top
    
    For n = 1 To GridPO.Cols - 1
        GridPO.ColWidth(n) = 1200
        Grid.ColWidth(n) = 1200
        GridFittings.ColWidth(n) = 1200
    Next
    GridPO.Width = 7 * 1250
    Grid.Width = GridPO.Width
    GridFittings.Width = Grid.Width
    GridFittings.Height = (GridFittings.Rows) * 500
    Grid.Height = GridFittings.Height
    GridPO.Height = GridFittings.Height

    GridOA.Height = Gridsales.Height + 150
    GridDom.Height = Gridsales.Height + 150
    GridDom.Width = GridDom.Width + 100
    GridDom.Top = 0
    
    GridOA.GridLinesFixed = flexGridInset
    GridDom.GridLinesFixed = flexGridInset
    Gridsales.GridLinesFixed = flexGridInset
    
    GridOA.Width = GridPO.Width
    GridDom.Width = Grid.Width
    Gridsales.Width = GridFittings.Width
    
    
    'GridPO.Top = 100
    'GridPO.Left = CmdOABook.Width
    'GridSales.Height = GridOA.Height
    'getwidthOA
End Function



Private Function GetFittingPending()
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Dim mOatype As String
    GridFittings.Rows = 3
    GridFittings.Cols = 7
    GridFittings.ColWidth(0) = 0
    GridFittings.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 4) = "CURRENT MONTH FITTINGS"
    GridFittings.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    GridFittings.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    GridFittings.Col = 1
    GridFittings.Row = 0
    GridFittings.CellForeColor = vbBlack
    GridFittings.CellFontBold = True
    GridFittings.CellAlignment = vbCenter
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(0) = True
    For i = 1 To 6
        GridFittings.Col = i
        GridFittings.Row = 0
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
    Next
    GridFittings.TextMatrix(1, 1) = "Pending (Kgs)"
    GridFittings.TextMatrix(1, 2) = "Pending (Pcs)"
    GridFittings.TextMatrix(1, 3) = "Value"
    GridFittings.TextMatrix(1, 4) = "Pending (Kgs)"
    GridFittings.TextMatrix(1, 5) = "Pending (Pcs)"
    GridFittings.TextMatrix(1, 6) = "Value"
    For i = 1 To 6
        GridFittings.Col = i
        GridFittings.Row = 1
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
        GridFittings.CellBackColor = &HC0FFC0
    Next
    GridFittings.TextMatrix(2, 1) = "Domestic & Export"
    GridFittings.TextMatrix(2, 2) = "Domestic & Export"
    GridFittings.TextMatrix(2, 3) = "Domestic & Export"
    GridFittings.TextMatrix(2, 4) = "Domestic & Export"
    GridFittings.TextMatrix(2, 5) = "Domestic & Export"
    GridFittings.TextMatrix(2, 6) = "Domestic & Export"
    For i = 1 To 6
        GridFittings.Col = i
        GridFittings.Row = 2
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
        GridFittings.CellBackColor = vbGreen
    Next
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(2) = True
    i = 3
    GridFittings.Rows = 4
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittings.inf")
    
    If FindValue("Select isnull(Name,'') from sysobjects where name = 'TmpOrder123'") <> "" Then
        CnnDatabase.Execute "Drop table TmpOrder123"
    End If
    
    mStr = "  Select Type,Pending as [Pending (Kgs)],Qty2 - isnull((Select isnull(Sum(Abs(Qty2)),0) From Stock S Where Branch='HO' And Yearcode>='00101042017' And Subtype='OC' " _
        & " And OrdNumber = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl),0)  as [Pending (Pcs)], " _
        & " Round(Pending*Rate,0) as Amt,Case When Month(Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Pending  Else 0 End as [CurrMon Pend (Kgs)], " _
        & " Case When Month(Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Qty2-isnull((Select isnull(Sum(Abs(Qty2)),0) From Stock S Where Branch='HO' And Yearcode>='00101042017' And Subtype='OC' " _
        & " And OrdNumber = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl),0) Else 0 End as [CurrMon Pend (Pcs)], " _
        & "(Case When Month(Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End) as [CurrMonAmt] " _
        & " into TmpOrder123 From Ordersstk  Where Branch='HO' And SubType = 'OS' And Pending>0 and type in (" + mOatype + ") " _
        & " And Closeflag=0 and cancflag = 0  And Ordersstk.Code in (Select Code from ItemMaster Where Flag='L' And GRP in ( '100573')) " _
        & " group by pending,Qty2,rate,MONTH(Docdate),yearcode,type,prefix,sno,srl,year(docdate) "
    
    CnnDatabase.Execute mStr
    
    mStr = "Select '',Round(Sum([Pending (Kgs)]),0) as PKgs,Round(Sum([Pending (Pcs)]),0) as Ppcs,Round(SUM(Amt),0) as Amt," _
        & " Round(sum([CurrMon Pend (Kgs)]),0) as  Cpkgs,Round(sum([CurrMon Pend (Pcs)]),0) as Cppcs,Round(sum([CurrMonAmt]),0) as CurrAmt from TmpOrder123 Where Type in (" + mOatype + ") "
    
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridFittings.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridFittings.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridFittings.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridFittings.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridFittings.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridFittings.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridFittings.Rows = GridFittings.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    
    
    
    
    
    'Domestic
    Grid.Rows = 3
    Grid.Cols = 7
    Grid.ColWidth(0) = 0
    Grid.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 4) = "CURRENT MONTH FITTINGS"
    Grid.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    Grid.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    Grid.Col = 1
    Grid.Row = 0
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.CellAlignment = vbCenter
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(0) = True
    For i = 1 To 6
        Grid.Col = i
        Grid.Row = 0
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
    Next
    Grid.TextMatrix(1, 1) = "Pending (Kgs)"
    Grid.TextMatrix(1, 2) = "Pending (Pcs)"
    Grid.TextMatrix(1, 3) = "Value"
    Grid.TextMatrix(1, 4) = "Pending (Kgs)"
    Grid.TextMatrix(1, 5) = "Pending (Pcs)"
    Grid.TextMatrix(1, 6) = "Value"
    For i = 1 To 6
        Grid.Col = i
        Grid.Row = 1
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = &HC0FFC0
    Next
    i = 2
    Grid.TextMatrix(2, 1) = "Domestic"
    Grid.TextMatrix(2, 2) = "Domestic"
    Grid.TextMatrix(2, 3) = "Domestic"
    Grid.TextMatrix(2, 4) = "Domestic"
    Grid.TextMatrix(2, 5) = "Domestic"
    Grid.TextMatrix(2, 6) = "Domestic"
    For i = 1 To 6
        Grid.Col = i
        Grid.Row = 2
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = vbGreen
    Next
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(2) = True
    i = 2
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsDom.inf")
    
    mStr = "Select '',Round(Sum([Pending (Kgs)]),0) as PKgs,Round(Sum([Pending (Pcs)]),0) as Ppcs,Round(SUM(Amt),0) as Amt," _
        & " Round( sum([CurrMon Pend (Kgs)]),0) as Cpkgs,Round(sum([CurrMon Pend (Pcs)]),0) as Cppcs,Round(sum([CurrMonAmt]),0) as CurrAmt from TmpOrder123 Where Type in (" + mOatype + ") "
    
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Grid.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Grid.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Grid.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Grid.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Grid.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Grid.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Grid.Rows = Grid.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    
    'Export
    GridPO.Rows = 3
    GridPO.Cols = 7
    GridPO.ColWidth(0) = 0
    GridPO.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 4) = "CURRENT MONTH FITTINGS"
    GridPO.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    GridPO.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    GridPO.Col = 1
    GridPO.Row = 0
    GridPO.CellForeColor = vbBlack
    GridPO.CellFontBold = True
    GridPO.CellAlignment = vbCenter
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(0) = True
    For i = 1 To 6
        GridPO.Col = i
        GridPO.Row = 0
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
    Next
    GridPO.TextMatrix(1, 1) = "Pending (Kgs)"
    GridPO.TextMatrix(1, 2) = "Pending (Pcs)"
    GridPO.TextMatrix(1, 3) = "Value"
    GridPO.TextMatrix(1, 4) = "Pending (Kgs)"
    GridPO.TextMatrix(1, 5) = "Pending (Pcs)"
    GridPO.TextMatrix(1, 6) = "Value"
    For i = 1 To 6
        GridPO.Col = i
        GridPO.Row = 1
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = &HC0FFC0
    Next
    i = 2
    GridPO.TextMatrix(2, 1) = "Export"
    GridPO.TextMatrix(2, 2) = "Export"
    GridPO.TextMatrix(2, 3) = "Export"
    GridPO.TextMatrix(2, 4) = "Export"
    GridPO.TextMatrix(2, 5) = "Export"
    GridPO.TextMatrix(2, 6) = "Export"
    For i = 1 To 6
        GridPO.Col = i
        GridPO.Row = 2
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = vbGreen
    Next
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(2) = True
    i = 2
    i = i + 1
    GridPO.Rows = GridPO.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsExp.inf")
    
    mStr = "Select '',Round(Sum([Pending (Kgs)]),0) as PKgs,round(Sum([Pending (Pcs)]),0) as Ppcs,Round(SUM(Amt),0) as Amt," _
        & " Round(sum([CurrMon Pend (Kgs)]),0) Cpkgs,round(sum([CurrMon Pend (Pcs)]),0) as Cppcs,Round(sum([CurrMonAmt]),0) as CurrAmt from TmpOrder123 Where Type in (" + mOatype + ") "
    
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridPO.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridPO.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridPO.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridPO.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridPO.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridPO.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridPO.Rows = GridPO.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
 '  GridDom.Rows = GridDom.Rows - 2
 '  GridOA.Rows = GridOA.Rows - 1
 '  Gridsales.Rows = Gridsales.Rows - 2
    GridFittings.ColWidth(6) = 1400
    GridFittings.ColWidth(1) = 1400
    GridFittings.ColWidth(2) = 1400
    GridFittings.ColWidth(3) = 1400
    GridFittings.ColWidth(4) = 1400
    GridFittings.ColWidth(5) = 1400
    GridFittings.Width = 6 * 1400 + (100)
    GridFittings.Visible = True
    Dim m As Integer
    m = 0
    GridFittings.Rows = GridFittings.Rows - 1
    GridFittings.Height = (GridFittings.Rows) * 500
    GridFittings.Left = Gridsales.Left
    Grid.Visible = True
    Grid.Height = (Grid.Rows) * 500
    Grid.Left = GridDom.Left
    Grid.ColWidth(6) = 1410
    Grid.ColWidth(1) = 1410
    Grid.ColWidth(2) = 1410
    Grid.ColWidth(3) = 1410
    Grid.ColWidth(4) = 1410
    Grid.ColWidth(5) = 1410
    Grid.Width = 6 * 1410 + (100)
    Grid.Visible = True
    Grid.ColWidth(0) = 0
   ' GridOA.Rows = GridOA.Rows - 1
    GridOA.Height = GridDom.Height
    GridPO.Left = CmdOABook.Width + 250
    GridPO.Height = (Grid.Rows) * 500
    GridPO.ColWidth(0) = 0
    Grid.ColWidth(0) = 0
    GridPO.ColWidth(6) = 1410
    GridPO.ColWidth(1) = 1410
    GridPO.ColWidth(2) = 1410
    GridPO.ColWidth(3) = 1410
    GridPO.ColWidth(4) = 1410
    GridPO.ColWidth(5) = 1410
    GridPO.Width = 6 * 1410 + (100)
    GridPO.Rows = GridPO.Rows - 1
    GridPO.Height = (GridPO.Rows) * 500
    Grid.Rows = Grid.Rows - 1
    Grid.Height = (Grid.Rows) * 500
    
    GridPO.Visible = True
    Gridsales.Height = (Gridsales.Rows * 450)
    GridPO.Top = GridOA.Height + 100
    Grid.Top = GridPO.Top
    GridFittings.Top = GridPO.Top
    
    'getwidthOA
    For n = 1 To GridPO.Cols - 1
        GridPO.ColWidth(n) = 1350
        Grid.ColWidth(n) = 1350
        GridFittings.ColWidth(n) = 1350
    Next
    GridPO.Width = 6 * 1400
    
    Grid.Width = GridPO.Width
    GridFittings.Width = Grid.Width
    GridFittings.Height = (GridFittings.Rows) * 500
    Grid.Height = GridFittings.Height
    GridPO.Height = GridFittings.Height


    GridOA.GridLinesFixed = flexGridInset
    GridDom.GridLinesFixed = flexGridInset
    Gridsales.GridLinesFixed = flexGridInset
    
    GridOA.Width = GridPO.Width
    GridDom.Width = Grid.Width
    Gridsales.Width = GridFittings.Width

End Function
Private Function getwidth()
   If Screen.Width <= 20490 Then
        Dim n As Integer
        For n = 2 To Gridsales.Cols - 1
            Gridsales.ColWidth(1) = 1300
            GridOA.ColWidth(1) = 1300
            GridDom.ColWidth(1) = 1300
            Gridsales.ColWidth(n) = 1200
            GridOA.ColWidth(n) = 1200
            GridDom.ColWidth(n) = 1200
        Next
        Gridsales.Width = Gridsales.Cols * 1080
        GridOA.Width = Gridsales.Width
        GridDom.Width = Gridsales.Width
        GridOA.Left = CmdOABook.Width + 200
        GridDom.Left = GridOA.Width + 200 + CmdOABook.Width + 200
        Gridsales.Left = GridOA.Width + 200 + CmdOABook.Width + 200 + GridDom.Width
   End If
   ' Screen.Width
End Function
Private Function getwidthGRN()
   If Screen.Width <= 20490 Then
        Dim n As Integer
        For n = 2 To Gridsales.Cols - 1
            Gridsales.ColWidth(1) = 1300
            GridOA.ColWidth(1) = 1300
            Gridsales.ColWidth(n) = 1300
            GridOA.ColWidth(n) = 1300
        Next
        Gridsales.Width = Gridsales.Cols * 1200
        GridOA.Width = Gridsales.Width
        'GridDom.Width = GridSales.Width
        GridOA.Left = CmdOABook.Width + 200
        Gridsales.Left = GridOA.Width + CmdOABook.Width
        'GridSales.Left = GridOA.Width + 200 + CmdOABook.Width + 200 + GridDom.Width
   End If
   ' Screen.Width
End Function


Private Function getwidthOA()
   If Screen.Width <= 20490 Then
        Dim n As Integer
        For n = 1 To Gridsales.Cols - 1
            Gridsales.ColWidth(n) = 1200
            GridOA.ColWidth(n) = 1200
            GridDom.ColWidth(n) = 1200
        Next
        For n = 1 To GridFittings.Cols - 1
            GridFittings.ColWidth(n) = 1000
            GridPO.ColWidth(n) = 1000
            Grid.ColWidth(n) = 1000
        Next
        
        Gridsales.Width = Gridsales.Cols * 1050
        GridOA.Width = Gridsales.Width
        GridDom.Width = Gridsales.Width
        GridFittings.Width = Gridsales.Width
        GridPO.Width = Gridsales.Width
        Grid.Width = Gridsales.Width
        GridOA.Left = CmdOABook.Width + 200
        GridPO.Left = CmdOABook.Width + 200
        GridDom.Left = GridOA.Width + 70 + CmdOABook.Width + 200
        Grid.Left = GridDom.Left
        Gridsales.Left = GridOA.Width + 200 + CmdOABook.Width + 100 + GridDom.Width
        GridFittings.Left = Gridsales.Left
        'GridOA.Left = GridPO.Left
       ' Grid.Visible = True
'        --GridFittings = gridsales
        '-Grid = griddom
        'Grid.Visible = True
        'Grid.Top = 0
        'GridPO.Top = 0
   End If
   ' Screen.Width
End Function
Private Function getwidthSales()
   
   If Screen.Width <= 20490 Then
        Dim n As Integer
        For n = 1 To Gridsales.Cols - 1
            Gridsales.ColWidth(n) = 1200
            GridOA.ColWidth(n) = 1200
            GridDom.ColWidth(n) = 1200
            GridOA.ColWidth(1) = 1250
            Grid.ColWidth(n) = 1200
            GridOA.ColWidth(1) = 1300
            GridDom.ColWidth(1) = 1300
            Gridsales.ColWidth(1) = 1300
        Next
        Grid.ColWidth(n) = 1000
        Gridsales.Width = Gridsales.Cols * 1050
        GridOA.Width = Gridsales.Width
        GridDom.Width = Gridsales.Width
        Grid.Width = Gridsales.Width
        GridOA.Left = 0
        GridOA.Left = CmdOABook.Width + 200
        Grid.Left = GridOA.Width + 70 + CmdOABook.Width + 200
        'Grid.Left = GridDom.Left
        Gridsales.Left = GridOA.Width + 200 + CmdOABook.Width + 100 + GridDom.Width
        'GridFittings.Left = GridSales.Left
        'GridOA.Left = GridPO.Left
'        --GridFittings = gridsales
        '-Grid = griddom
       ' GridPO.Top = 0
   End If
   ' Screen.Width
End Function


Private Sub CmdPurch_Click()
   Dim mRs As New ADODB.Recordset
   Dim mYearCode As String
   mYearCode = GetYearCode(Now)
   PicPurch.Visible = True
   picSales.Visible = False
   mStr = "Select Code,Round(Sum(Qty),2) as Qty,0 as Value , Round(Sum(Pending),0) as Pending, 0 as [Pending Amt],Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),2) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*0 Else 0 End),0) as CurrmnthAmt,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending Else 0 End),2) as CurrmnthPend,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending*0 Else 0 End),0) as CurrmnthPendAmt  From INdentstk Where Pending>0 And Cancflag =0 And closeflag =0 And Subtype ='IP' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By code  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridINdent.Cols = 10
    GridINdent.Rows = 4
    GridINdent.FixedRows = 3
    GridINdent.TextMatrix(0, 0) = "PURCHASE"
    GridINdent.Col = 0
    GridINdent.Row = 0
    GridINdent.CellFontBold = True
    GridINdent.CellFontSize = 11
    GridINdent.CellForeColor = vbBlack
    GridINdent.CellFontName = "Tahoma"
    GridINdent.CellFontUnderline = True
    GridINdent.ColWidth(0) = 1600
    GridINdent.RowHeight(0) = 450
    GridINdent.GridLinesFixed = flexGridDots
    
    GridINdent.Width = frmmain.Width - 600
    
        
    Dim i As Integer
    
    
    For i = 2 To 5
        GridINdent.Col = i
        GridINdent.Row = 1
        GridINdent.CellAlignment = flexAlignCenterTop
        GridINdent.CellFontBold = True
        GridINdent.CellFontSize = 9
    Next
    
    GridINdent.TextMatrix(1, 2) = "CURRENT YEAR"
    GridINdent.TextMatrix(1, 3) = "CURRENT YEAR"
    GridINdent.TextMatrix(1, 4) = "CURRENT YEAR"
    GridINdent.TextMatrix(1, 5) = "CURRENT YEAR"
    GridINdent.Col = 2
    GridINdent.Row = 1
    GridINdent.CellForeColor = vbBlack
    GridINdent.CellFontBold = True
    
    
    GridINdent.MergeCells = flexMergeFree
    GridINdent.MergeRow(1) = True
    
    
    GridINdent.TextMatrix(2, 1) = "Code"
    GridINdent.TextMatrix(2, 2) = "Qty"
    GridINdent.TextMatrix(2, 3) = "Value"
    GridINdent.TextMatrix(2, 4) = "Pending Qty"
    GridINdent.TextMatrix(2, 5) = "Pending Value"
    
    GridINdent.TextMatrix(2, 6) = "Qty"
    GridINdent.TextMatrix(2, 7) = "Value"
    GridINdent.TextMatrix(2, 8) = "Pending Qty"
    GridINdent.TextMatrix(2, 9) = "Pending Value"
    
    GridINdent.TextMatrix(1, 6) = "CURRENT MONTH"
    GridINdent.TextMatrix(1, 7) = "CURRENT MONTH"
    GridINdent.TextMatrix(1, 8) = "CURRENT MONTH"
    GridINdent.TextMatrix(1, 9) = "CURRENT MONTH"
    GridINdent.Col = 6
    GridINdent.Row = 1
    GridINdent.CellForeColor = vbBlack
    GridINdent.CellFontBold = True
    GridINdent.MergeCells = flexMergeFree
    GridINdent.MergeRow(1) = True
    For i = 6 To 9
        GridINdent.Col = i
        GridINdent.Row = 1
        GridINdent.CellAlignment = flexAlignCenterTop
        GridINdent.CellFontBold = True
        GridINdent.CellFontSize = 9
    Next
    
    
    For i = 1 To GridINdent.Cols - 1
        GridINdent.Col = i
        GridINdent.Row = 2
        GridINdent.CellAlignment = flexAlignCenterTop
        GridINdent.CellFontBold = True
        GridINdent.CellFontSize = 8
        GridINdent.CellForeColor = vbBlack
    Next
    
    
    GridINdent.Rows = GridINdent.Rows + 1
    
    GridINdent.TextMatrix(3, 0) = "Indent"
    
    GridINdent.Col = 0
    GridINdent.Row = 3
    GridINdent.CellFontBold = True
    GridINdent.CellFontSize = 10
    GridINdent.CellForeColor = vbBlack
   
    GridINdent.FixedRows = 1
    GridINdent.GridLinesFixed = flexGridNone
    'GridIndent.Rows = GridIndent.Rows + 1
    
    i = 3
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridINdent.TextMatrix(i, 1) = mRs.Fields(0)
            GridINdent.TextMatrix(i, 2) = mRs.Fields(1)
            GridINdent.TextMatrix(i, 3) = mRs.Fields(2)
            GridINdent.TextMatrix(i, 4) = mRs.Fields(3)
            GridINdent.TextMatrix(i, 5) = mRs.Fields(4)
            mQty = mQty + mRs.Fields(1)
            mVal = mVal + mRs.Fields(2)
            mPending = mPending + mRs.Fields(3)
            mValPending = mValPending + mRs.Fields(4)
            
            GridINdent.TextMatrix(i, 6) = mRs.Fields(5)
            GridINdent.TextMatrix(i, 7) = mRs.Fields(6)
            GridINdent.TextMatrix(i, 8) = mRs.Fields(7)
            GridINdent.TextMatrix(i, 9) = mRs.Fields(8)
            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(5)
            mValCurrMonth = mValCurrMonth + mRs.Fields(6)
            mPendingCurrMonth = mPendingCurrMonth + mRs.Fields(7)
            mValPendingCurrMonth = mValPendingCurrMonth + mRs.Fields(8)
             
             i = i + 1
            GridINdent.Rows = GridINdent.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    'GridIndent.ColWidth(0) = 0
    'GridIndent.FixedRows = 2
    Dim n As Integer, m As Integer
    For n = 1 To GridINdent.Cols - 1
        GridINdent.ColWidth(n) = 1300
        m = m + 1300
    Next
    
    GridINdent.Height = GridINdent.Rows * 450
    
    GridINdent.TextMatrix(i, 0) = "Total of Indent"
    GridINdent.Col = 0
    GridINdent.Row = i
    GridINdent.CellForeColor = vbBlack
    
    GridINdent.TextMatrix(i, 2) = mQty
    GridINdent.TextMatrix(i, 3) = mVal
    GridINdent.TextMatrix(i, 4) = mPending
    GridINdent.TextMatrix(i, 5) = mValPending
    GridINdent.TextMatrix(i, 6) = mQtyCurrMonth
    GridINdent.TextMatrix(i, 7) = mValCurrMonth
    GridINdent.TextMatrix(i, 8) = mPendingCurrMonth
    GridINdent.TextMatrix(i, 9) = mValPendingCurrMonth
    For n = 2 To 9
        GridINdent.Col = n
        GridINdent.Row = i
        GridINdent.CellAlignment = flexAlignRightBottom
        GridINdent.CellFontBold = True
        GridINdent.CellFontSize = 9
    Next
    Dim Y As Integer
    For n = 3 To GridINdent.Rows - 1
        For Y = 1 To GridINdent.Cols - 1
            GridINdent.Col = Y
            GridINdent.Row = n
            GridINdent.CellBackColor = &HFFC0C0
        Next
    Next
    
    GridPO.Top = GridINdent.Height
    
    
'    If GridINdent.Rows > 4 Then
'        GridINdent.TextMatrix(3, 10) = "-"
'        GridINdent.Col = 10
'        GridINdent.Row = 3
'        GridINdent.CellFontBold = True
'        GridINdent.CellFontSize = 15
'    End If
    GridINdent.Rows = GridINdent.Rows - 1
    
    'Purchase Order
    'mStr = "Select Code,xOd,xThk,xlength,xgrade,xSpec,xNoi,xWfi,xRadius,Round(Sum(Qty),2) as Qty,0 as Value , Round(Sum(Pending),0) as Pending, 0 as [Pending Amt] From INdentstk Where Pending>0 And Cancflag =0 And closeflag =0 And Subtype ='IP' And Docdate>='01-Apr-2016' And Code in ('SSPS','SSTS','SSUS','SSBS') group By code,xOd,xThk,xlength,xgrade,xSpec,xNoi,xWfi,xRadius"
    mStr = "Select Code,Round(Sum(Qty),2) as Qty,Round(Sum(Qty*rate),0) as Value , Round(Sum(Pending),2) as Pending, Round(Sum(Pending*rate),0) as [Pending Amt],Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),2) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending Else 0 End),2) as CurrmnthPend,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Pending*rate Else 0 End),0) as CurrmnthPendAmt  From Ordersstk Where Type in ('SDR','SIR','SII','PDI','PDW','MRI','MRP') And Pending>0 And Cancflag =0 And closeflag =0 And Subtype ='Op' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By code  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridPO.Cols = 10
    GridPO.Rows = 2
    GridPO.FixedRows = 1
    GridPO.ColWidth(0) = 1600
    GridPO.RowHeight(0) = 450
    GridPO.GridLinesFixed = flexGridNone
    
    GridPO.Width = frmmain.Width - 600
    
        
 '   Dim i As Integer
    
    
     
    
    'GridPo.Rows = GridPo.Rows + 1
    
    GridPO.TextMatrix(1, 0) = "Order"
    
    GridPO.Col = 0
    GridPO.Row = 1
    GridPO.CellFontBold = True
    GridPO.CellFontSize = 10
    GridPO.CellForeColor = vbBlack
    GridPO.GridLinesFixed = flexGridNone
    
    
    i = 1
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridPO.TextMatrix(i, 1) = mRs.Fields(0)
            GridPO.TextMatrix(i, 2) = mRs.Fields(1)
            GridPO.TextMatrix(i, 3) = mRs.Fields(2)
            GridPO.TextMatrix(i, 4) = mRs.Fields(3)
            GridPO.TextMatrix(i, 5) = mRs.Fields(4)
            mQty = mQty + mRs.Fields(1)
            mVal = mVal + mRs.Fields(2)
            mPending = mPending + mRs.Fields(3)
            mValPending = mValPending + mRs.Fields(4)
            GridPO.TextMatrix(i, 6) = mRs.Fields(5)
            GridPO.TextMatrix(i, 7) = mRs.Fields(6)
            GridPO.TextMatrix(i, 8) = mRs.Fields(7)
            GridPO.TextMatrix(i, 9) = mRs.Fields(8)
            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(5)
            mValCurrMonth = mValCurrMonth + mRs.Fields(6)
            mPendingCurrMonth = mPendingCurrMonth + mRs.Fields(7)
            mValPendingCurrMonth = mValPendingCurrMonth + mRs.Fields(8)
            
            i = i + 1
            GridPO.Rows = GridPO.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    m = 0
    For n = 1 To GridPO.Cols - 1
        GridPO.ColWidth(n) = 1300
        m = m + 1300
    Next
    
    GridPO.Height = GridPO.Rows * 500
    
    GridPO.TextMatrix(i, 0) = "Total of Order"
    GridPO.Col = 0
    GridPO.Row = i
    GridPO.CellForeColor = vbBlack
    GridPO.TextMatrix(i, 2) = mQty
    GridPO.TextMatrix(i, 3) = mVal
    GridPO.TextMatrix(i, 4) = mPending
    GridPO.TextMatrix(i, 5) = mValPending
    GridPO.TextMatrix(i, 6) = mQtyCurrMonth
    GridPO.TextMatrix(i, 7) = mValCurrMonth
    GridPO.TextMatrix(i, 8) = mPendingCurrMonth
    GridPO.TextMatrix(i, 9) = mValPendingCurrMonth
    For n = 2 To 9
        GridPO.Col = n
        GridPO.Row = i
        GridPO.CellAlignment = flexAlignRightBottom
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
    Next
    
    
    GridPO.Top = GridINdent.Height
    
'    If GridPo.Rows >= 3 Then
'        GridPo.TextMatrix(1, 10) = "-"
'        GridPo.Col = 10
'        GridPo.Row = 1
'        GridPo.CellFontBold = True
'        GridPo.CellFontSize = 15
'    End If
  '  GridPo.Rows = GridPo.Rows - 1
    
    
    'GRN
    GridGRN.ColWidth(0) = 1600
    GridGRN.RowHeight(0) = 450
    
    GridGRN.Cols = 8
    GridGRN.Rows = 4
 
    For i = 2 To 5
        GridGRN.Col = i
        GridGRN.Row = 1
        GridGRN.CellAlignment = flexAlignCenterTop
        GridGRN.CellFontBold = True
        GridGRN.CellFontSize = 9
    Next
    
    GridGRN.TextMatrix(1, 2) = "CURRENT YEAR"
    GridGRN.TextMatrix(1, 3) = "CURRENT YEAR"
    GridGRN.TextMatrix(1, 4) = "CURRENT YEAR"
   ' GridGRN.TextMatrix(1, 5) = "CURRENT YEAR"
    GridGRN.Col = 2
    GridGRN.Row = 1
    GridGRN.CellForeColor = vbBlack
    GridGRN.CellFontBold = True
    
    
    GridGRN.MergeCells = flexMergeFree
    GridGRN.MergeRow(1) = True
    'GridGRN.MergeCol(11) = True
    'GridGRN.MergeCol(12) = True
    'GridGRN.MergeCol(13) = True
    'GridGRN.MergeCol(10) = True
    
    
    GridGRN.TextMatrix(2, 1) = "Code"
    'GridGRN.TextMatrix(2, 2) = "OD"
    'GridGRN.TextMatrix(2, 3) = "THK"
    'GridGRN.TextMatrix(2, 4) = "LENGTH"
    'GridGRN.TextMatrix(2, 5) = "GRADE"
    'GridGRN.TextMatrix(2, 6) = "SPEC"
    'GridGRN.TextMatrix(2, 7) = "NOI"
    'GridGRN.TextMatrix(2, 8) = "WFI"
    'GridGRN.TextMatrix(2, 9) = "RADIUS"
    
    GridGRN.TextMatrix(2, 2) = "Total Qty"
    GridGRN.TextMatrix(2, 3) = "Transit Qty"
    GridGRN.TextMatrix(2, 4) = "Rec. Qty"
    
     GridGRN.TextMatrix(2, 5) = "Total Qty"
    GridGRN.TextMatrix(2, 6) = "Transit Qty"
    GridGRN.TextMatrix(2, 7) = "Rec. Qty"
    
    GridGRN.TextMatrix(1, 5) = "CURRENT MONTH"
    GridGRN.TextMatrix(1, 6) = "CURRENT MONTH"
    GridGRN.TextMatrix(1, 7) = "CURRENT MONTH"
    'GridGRN.TextMatrix(1, 9) = "CURRENT MONTH"
    GridGRN.Col = 6
    GridGRN.Row = 1
    GridGRN.CellForeColor = vbBlack
    GridGRN.CellFontBold = True
    GridGRN.MergeCells = flexMergeFree
    GridGRN.MergeRow(1) = True
    For i = 5 To 7
        GridGRN.Col = i
        GridGRN.Row = 1
        GridGRN.CellAlignment = flexAlignCenterTop
        GridGRN.CellFontBold = True
        GridGRN.CellFontSize = 9
    Next
    
    
    For i = 1 To GridGRN.Cols - 1
        GridGRN.Col = i
        GridGRN.Row = 2
        GridGRN.CellAlignment = flexAlignCenterTop
        GridGRN.CellFontBold = True
        GridGRN.CellFontSize = 8
        GridGRN.CellForeColor = vbBlack
    Next
    
    
    GridGRN.Rows = GridGRN.Rows + 1
    
    GridGRN.TextMatrix(3, 0) = "GRN"
    
    GridGRN.Col = 0
    GridGRN.Row = 3
    GridGRN.CellFontBold = True
    GridGRN.CellFontSize = 10
    GridGRN.CellForeColor = vbBlack
    GridGRN.GridLinesFixed = flexGridNone
    'GridGRN.Rows = GridGRN.Rows + 1
    
    i = 3
    'Dim
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    
    mQtyCurrMonth = 0: mPendingCurrMonth = 0: mValCurrMonth = 0: mValPendingCurrMonth = 0
    
    mStr = " Select Code,Round(Sum(Qty),2) as TotQty,Round(Sum(Case When LEFT(Authorise,1) ='N' Then Qty Else 0 End),2) as TransQty, " _
            & " Round(Sum(Case When LEFT(Authorise,1) ='A' Then Qty Else 0 End),2) as RecQty, " _
            & " Round(Sum(Case When Month(docdate) = Month(getdate()) Then Qty Else 0 End),2) as TotQtyCurmon, " _
            & " Round(Sum(Case When month(docdate) = Month(getdate()) Then Case When LEFT(Authorise,1) ='N' Then Qty Else 0 End else 0 End),2) as TransQtyCurMon, " _
            & " Round(Sum(Case When month(docdate) = Month(getdate()) Then Case When LEFT(Authorise,1) ='A' Then Qty Else 0 End else 0 End),2) as RecQtyCurMon " _
            & "  from Stock Where YearCode = '" + mYearCode + "' And Subtype = 'IC' And Code in ('S.S. ROUND BAR','S.S.R.Bar','SSPS','SSTS','SSUS','SSBS')  Group By Code "
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridGRN.TextMatrix(i, 1) = mRs.Fields(0)
            GridGRN.TextMatrix(i, 2) = mRs.Fields(1)
            GridGRN.TextMatrix(i, 3) = mRs.Fields(2)
            GridGRN.TextMatrix(i, 4) = mRs.Fields(3)
            GridGRN.TextMatrix(i, 5) = mRs.Fields(4)
            mQty = mQty + mRs.Fields(1)
            mVal = mVal + mRs.Fields(2)
            mPending = mPending + mRs.Fields(3)
            mValPending = mValPending + mRs.Fields(4)
            
            GridGRN.TextMatrix(i, 6) = mRs.Fields(5)
            GridGRN.TextMatrix(i, 7) = mRs.Fields(6)
           ' GridGRN.TextMatrix(i, 8) = mRs.Fields(7)
           ' GridGRN.TextMatrix(i, 9) = mRs.Fields(8)
            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(5)
            mValCurrMonth = mValCurrMonth + mRs.Fields(6)
            'mPendingCurrMonth = mPendingCurrMonth + mRs.Fields(7)
            'mValPendingCurrMonth = mValPendingCurrMonth + mRs.Fields(8)
             
             i = i + 1
            GridGRN.Rows = GridGRN.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    'GridGRN.ColWidth(0) = 0
    'GridGRN.FixedRows = 2
    'Dim n As Integer, m As Integer
    For n = 1 To GridGRN.Cols - 1
        GridGRN.ColWidth(n) = 1300
        m = m + 1300
    Next
    
    GridGRN.Height = GridGRN.Rows * 450
    
    GridGRN.TextMatrix(i, 0) = "Total of GRN"
    GridGRN.Col = 0
    GridGRN.Row = i
    GridGRN.CellForeColor = vbBlack
    GridGRN.Width = GridINdent.Width
    GridGRN.TextMatrix(i, 2) = mQty
    GridGRN.TextMatrix(i, 3) = mVal
    GridGRN.TextMatrix(i, 4) = mPending
    GridGRN.TextMatrix(i, 5) = mValPending
    GridGRN.TextMatrix(i, 6) = mQtyCurrMonth
    GridGRN.TextMatrix(i, 7) = mValCurrMonth
   ' GridGRN.TextMatrix(i, 8) = mPendingCurrMonth
   ' GridGRN.TextMatrix(i, 9) = mValPendingCurrMonth
    For n = 2 To 7
        GridGRN.Col = n
        GridGRN.Row = i
        GridGRN.CellAlignment = flexAlignRightBottom
        GridGRN.CellFontBold = True
        GridGRN.CellFontSize = 9
    Next
    'Dim Y As Integer
    For n = 3 To GridGRN.Rows - 1
        For Y = 1 To GridGRN.Cols - 1
            GridGRN.Col = Y
            GridGRN.Row = n
            GridGRN.CellBackColor = &HFFC0C0
        Next
    Next
    
    GridGRN.ColWidth(1) = 1500
    GridINdent.ColWidth(1) = 1500
    GridPO.ColWidth(1) = 1500
    
    GridGRN.Top = GridPO.Height + GridINdent.Height + 200
    
    
 
    GridGRN.Rows = GridGRN.Rows - 1
    
    GridINdent.Cols = 11
    Dim mTMonth As String, mT As String
    mTMonth = Month(Now)
    If Val(mTMonth) = 4 Then mT = 1
    If Val(mTMonth) = 5 Then mT = 2
    If Val(mTMonth) = 6 Then mT = 3
    If Val(mTMonth) = 7 Then mT = 4
    If Val(mTMonth) = 8 Then mT = 5
    If Val(mTMonth) = 9 Then mT = 6
    If Val(mTMonth) = 10 Then mT = 7
    If Val(mTMonth) = 11 Then mT = 8
    If Val(mTMonth) = 12 Then mT = 9
    If Val(mTMonth) = 1 Then mT = 10
    If Val(mTMonth) = 2 Then mT = 11
    If Val(mTMonth) = 3 Then mT = 12
    GridINdent.TextMatrix(2, 10) = "Average Monthly"
    GridINdent.Col = 10
    GridINdent.Row = 2
    GridINdent.CellAlignment = flexAlignCenterTop
    GridINdent.CellFontBold = True
    GridINdent.CellFontSize = 8
    GridINdent.ColWidth(10) = 2000
    For i = 3 To GridINdent.Rows - 1
        GridINdent.TextMatrix(i, 10) = Val(GridINdent.TextMatrix(i, 2)) / Val(mT)
        GridINdent.Col = 10
        GridINdent.Row = i
        If i + 1 = GridINdent.Rows Then
            GridINdent.CellFontBold = True
        End If
        GridINdent.CellBackColor = vbYellow
    Next
    GridPO.Cols = 11
    
    'GridPo.TextMatrix(0, 10) = "Average Monthly"
    'GridPo.Col = 10
    'GridPo.Row = 0
    'GridPo.CellFontBold = True
    'GridPo.CellFontSize = 8
    GridPO.ColWidth(10) = 2000
    For i = 1 To GridPO.Rows - 1
        GridPO.TextMatrix(i, 10) = Val(GridPO.TextMatrix(i, 2)) / Val(mT)
        GridPO.Col = 10
        GridPO.Row = i
        If i + 1 = GridPO.Rows Then
            GridPO.CellFontBold = True
        End If
        GridPO.CellBackColor = vbYellow
    Next
        
  
End Sub

Private Sub CmdPurchase_Click()
    GridFittings.Visible = False:     frmmain.StatusBar1.Panels(1).text = "PURCHASE"
    GridOA.Visible = True
    GridDom.Visible = False
    Gridsales.Visible = True
    Gridsales.ScrollBars = flexScrollBarBoth
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Gridsales.Clear
    GridOA.Clear
    Grid.Visible = False
    GridOAProd.Clear
    GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    Dim mtype As String
    mtype = ReadFile1(App.Path + "\TfatPurType.inf")
   
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And (Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS','S.S.COIL') or Code Like 'SSFC%') "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Cols = 6
    Gridsales.Rows = 4
    Gridsales.FixedRows = 3
    Gridsales.Col = 0
    Gridsales.Row = 0
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 11
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridDots
    
    Gridsales.Width = frmmain.Width - 600
  Dim i As Integer
    For i = 1 To 5
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Gridsales.TextMatrix(0, 1) = "CURRENT YEAR"
    Gridsales.TextMatrix(0, 2) = "CURRENT YEAR"
    Gridsales.TextMatrix(0, 3) = "CURRENT YEAR"
    Gridsales.Col = 2
    Gridsales.Row = 0
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(0) = True
    Gridsales.TextMatrix(1, 1) = " "
    Gridsales.TextMatrix(1, 2) = "Purchase Qty"
    Gridsales.TextMatrix(1, 3) = "Value"
    
    Gridsales.TextMatrix(1, 4) = "Purchase Qty"
    Gridsales.TextMatrix(1, 5) = "Value"
    
    Gridsales.TextMatrix(0, 4) = "CURRENT MONTH"
    Gridsales.TextMatrix(0, 5) = "CURRENT MONTH"
    Gridsales.Col = 4
    Gridsales.Row = 0
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(0) = True
    For i = 1 To 5
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
    Next
    
    
    Gridsales.Rows = Gridsales.Rows + 1
    
    Gridsales.TextMatrix(1, 0) = "Purchase"
    
    Gridsales.Col = 0
    Gridsales.Row = 3
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10
    Gridsales.CellForeColor = vbBlack
   
    Gridsales.FixedRows = 1
    Gridsales.GridLinesFixed = flexGridNone
    'GridSales.Rows = GridSales.Rows + 1
    
    i = 3
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 1
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 2
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 3
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 4
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 5
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
     
             i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    Dim n As Integer, m As Integer
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next

    Gridsales.Height = Gridsales.Rows * 450
    For n = 1 To 4
        Gridsales.Col = n
        Gridsales.Row = i
        Gridsales.CellAlignment = flexAlignRightBottom
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    Dim Y As Integer
    For n = 2 To 2
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = vbGreen
        Next
    Next
    For n = 1 To 1
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = &HC0FFC0
        Next
    Next
    
    Gridsales.TextMatrix(2, 1) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 2) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 3) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 4) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 5) = "IMPORT & DOMESTIC"
    Gridsales.Col = 1
    Gridsales.Row = 2
    Gridsales.CellAlignment = flexAlignCenterTop
    Gridsales.CellBackColor = vbGreen
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(2) = True
   
    Gridsales.Row = 1
    Gridsales.Col = 1
    Gridsales.CellBackColor = &HC0FFC0
    Gridsales.CellFontBold = True
            
    Gridsales.Rows = Gridsales.Rows - 1
    
    
    
    mStr = "Select Case When Code like 'SSFC%' Then 'Flanges' Else Code End as Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And (Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS','S.S.COIL') or Code like 'SSFC%') Group By (Case When Code like 'SSFC%' Then 'Flanges' Else Code End) Order by 1"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    i = 5
    Gridsales.Rows = 7
    Gridsales.FixedRows = 0
    Gridsales.FixedCols = 0
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
           Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
           Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
           Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
           Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
           Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
            Gridsales.Col = 1
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 2
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 3
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 4
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 5
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    m = 0
    
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    Gridsales.Height = Gridsales.Rows * 500
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridNone
    Gridsales.Width = frmmain.Width - 600
    m = 0
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1700
    Next
    
    Gridsales.Width = m
    GridOAProd.Height = GridOAProd.Rows * 500
    GridOAProd.Cols = 6
    Gridsales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    Gridsales.Left = 100
    GridOAProd.Left = 100
    GridOA.Cols = 8
    GridOA.Rows = 4
    GridOA.FixedRows = 1
    GridOA.Col = 0
    GridOA.Row = 0
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 11
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontName = "Tahoma"
    GridOA.CellFontUnderline = True
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridDots
    
    'GridOA.Width = frmmain.Width - 600
    GridOA.Width = GridOAProd.Width
    GridOA.Left = GridOAProd.Width
    GridOA.Top = GridOAProd.Top
    GridOA.Cols = GridOAProd.Cols
    'Dim i As Integer
    
    
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    GridOA.TextMatrix(0, 1) = "CURRENT YEAR"
    GridOA.TextMatrix(0, 2) = "CURRENT YEAR"
    GridOA.TextMatrix(0, 3) = "CURRENT YEAR"
    GridOA.Col = 2
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    
    
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    
    
    GridOA.TextMatrix(1, 1) = "Code"
    GridOA.TextMatrix(1, 2) = "Purchase Qty"
    GridOA.TextMatrix(1, 3) = "Value"
    
    GridOA.TextMatrix(0, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(0, 5) = "CURRENT MONTH"
    
    GridOA.TextMatrix(1, 4) = "Purchase Qty"
    GridOA.TextMatrix(1, 5) = "Value"
    
     
    
    GridOA.Row = 1
    GridOA.Col = 1
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 2
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 3
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 4
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 5
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    
    
    GridOA.TextMatrix(2, 1) = "IMPORT "
    GridOA.TextMatrix(2, 2) = "IMPORT "
    GridOA.TextMatrix(2, 3) = "IMPORT "
    GridOA.TextMatrix(2, 4) = "IMPORT "
    GridOA.TextMatrix(2, 5) = "IMPORT "
    GridOA.TextMatrix(2, 0) = "-"
    GridOA.MergeRow(2) = True
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 2
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    
    GridOA.Col = 4
    GridOA.Row = 1
    GridOA.CellForeColor = vbBlack
    GridOA.CellBackColor = &HC0FFC0
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    
    
    For i = 1 To GridOA.Cols - 1
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 8
        GridOA.CellForeColor = vbBlack
    Next
    
    
    GridOA.Rows = GridOA.Rows + 1
    
    
    GridOA.Col = 0
    GridOA.Row = 2
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 10
    GridOA.CellForeColor = vbBlack
   
    GridOA.FixedRows = 1
    GridOA.GridLinesFixed = flexGridNone
    
    
    GridOAProd.Visible = True
    
     mtype = ReadFile1(App.Path + "\TfatPurTypeImp.inf")
   
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And (Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS','S.S.COIL') or Code Like 'SSFC%') "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    
    GridOA.Width = frmmain.Width - 600
        
    GridOA.Rows = 8
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOA.Rows = 24
    GridOA.Top = Gridsales.Top
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(3, 1) = "TOTAL"
            GridOA.Row = 3
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(3, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(3, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(3, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(3, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    i = 5
    mStr = "Select Case When Code like 'SSFc%' Then 'Flanges' Else Code End as Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And (Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS','S.S.Coil') or Code like 'SSFC%') Group By Case When Code like 'SSFc%' Then 'Flanges' Else Code End"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = mRs.Fields(0)
                GridOA.TextMatrix(i, 2) = mRs.Fields(1)
                GridOA.TextMatrix(i, 3) = mRs.Fields(2)
                GridOA.TextMatrix(i, 4) = mRs.Fields(3)
                GridOA.TextMatrix(i, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    'Domestic
    'Domestic
    GridOA.TextMatrix(i, 1) = "DOMESTIC "
    GridOA.TextMatrix(i, 2) = "DOMESTIC "
    GridOA.TextMatrix(i, 3) = "DOMESTIC "
    GridOA.TextMatrix(i, 4) = "DOMESTIC "
    GridOA.TextMatrix(i, 5) = "DOMESTIC "
    GridOA.TextMatrix(i, 0) = "-"
    GridOA.MergeRow(i) = True
    For n = 1 To 5
        GridOA.Col = n
        GridOA.Row = i
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    
    mtype = ReadFile1(App.Path + "\TfatPurTypeDom.Inf")
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And (Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS','S.S.COIL') or Code like 'SSFC%') "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(i, 1) = "TOTAL"
            GridOA.Row = i
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = i
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = i
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = i
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = i
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close



    mStr = "Select Case When Code like 'SSFC%' Then 'Flanges' Else Code end as Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And (Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS','S.S.COil') or Code like 'SSFC%') Group By Case When Code like 'SSFC%' Then 'Flanges' Else Code end"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly

    'For n = i To 23
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = i
            GridOA.CellBackColor = vbWhite
        Next
    'Next
i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = mRs.Fields(0)
                GridOA.TextMatrix(i, 2) = mRs.Fields(1)
                GridOA.TextMatrix(i, 3) = mRs.Fields(2)
                GridOA.TextMatrix(i, 4) = mRs.Fields(3)
                GridOA.TextMatrix(i, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
                   For m = 1 To 5
                        GridOA.Col = m
                        GridOA.Row = i
                        GridOA.CellBackColor = vbWhite
                   Next
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridOA.Rows = i
    GridOA.Width = m
    GridOA.Height = GridOA.Rows * 500
    GridOA.Top = 0
    Gridsales.Top = 0
    GridOA.Left = CmdOABook.Width + 500
    Gridsales.ColWidth(0) = 0
    GridOA.ColWidth(0) = 0
    Gridsales.Left = GridOA.Width + (CmdOABook.Width * 2) + 250
    Gridsales.Height = Gridsales.Rows * 450
    Gridsales.FixedRows = 1
    GridOAProd.Visible = False
    Gridsales.Width = GridOA.Width
    Gridsales.FixedCols = 1
    GridPO.Visible = False

    'getwidthGRN
    GetPurFittings
End Sub

Private Sub CmdRIndent_Click()
    Grid.Clear
    GridFittings.Visible = False:     frmmain.StatusBar1.Panels(1).text = "Indent Details"
    GridOA.Visible = False: GridOAProd.Visible = False
    Grid.Visible = False: GridDom.Visible = False:    Gridsales.Visible = False
    GridHR.Visible = False: GridPO.Visible = False
    Dim mYearCode As String, mYearCodeold As String
    mYearCode = GetYearCode(Now)
    mYearCodeold = GetYearCodeOld(Now)
    Dim mRs As New ADODB.Recordset
    If FindValue("Select isnull(name,'') from sysobjects Where name = 'TmpIndAddonNew'") <> "" Then
        CnnDatabase.Execute "Drop table TmpIndAddonNew"
    End If
   ' CnnDatabase.Execute "Select YearCode,Branch,Type,Prefix,Srl,Sno,F002,F054,F055,F056,F057,F058,F085,F086,F087,F088     into TmpIndAddonNew from Addon@D  where type   in (Select distinct code    " _
   '                     & " from doctypes where subtype='IP')"
    Dim msql As String
    msql = ReadFile1(App.Path + "\INDENT RM ROUNDBAR.txt")
    If msql <> "" Then
        msql = Replace(msql, "~YearCode", mYearCode)
        mRs.Open msql, CnnDatabase, adOpenStatic, adLockReadOnly
        Dim i As Integer
        i = 1
        Grid.Rows = 2
        Grid.Cols = 15
        
                Grid.TextMatrix(0, 1) = "SRL"
                Grid.TextMatrix(0, 2) = "GRADE"
                Grid.TextMatrix(0, 3) = "OD X THK "
                Grid.TextMatrix(0, 4) = "LENGTH"
                Grid.TextMatrix(0, 5) = "PARTY NAME"
                Grid.TextMatrix(0, 6) = "OA NO "
                Grid.TextMatrix(0, 7) = "WO NO"
                Grid.TextMatrix(0, 8) = "I QTY"
                Grid.TextMatrix(0, 9) = "ORDER QTY"
                Grid.TextMatrix(0, 10) = "PENDING "
                Grid.TextMatrix(0, 11) = "HOLD"
                Grid.TextMatrix(0, 12) = "HOLD 1"
                Grid.TextMatrix(0, 13) = "MATERIAL REQ DATE"
                Grid.TextMatrix(0, 14) = "DELIVERY DATE"
                For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = 0
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &H8000000D
                Next
                Dim mGrade As String, mOdThk As String
                Dim mIndQty As Double, mIndTotQty As Double, mPending As Double, mPendingTot As Double
                Dim mIndQtyOD As Double, mIndTotQtyOD As Double, mPendingOD As Double, mPendingTotOD As Double
                
                Dim x As Integer, Y As Integer
              '  Dim n As Integer
        If mRs.EOF <> True Then
            'Set Grid.DataSource = mRs
            Do While mRs.EOF <> True
                If mGrade = "" Then
                    Grid.TextMatrix(i, 1) = mRs!SubTot1
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    x = i
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                End If
                If mOdThk = "" Then
                    Grid.TextMatrix(i, 1) = mRs!SubTot2
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    Y = i
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                End If
                
                If mOdThk <> mRs!SubTot2 And mOdThk <> "" Then
                    Grid.TextMatrix(i, 1) = mOdThk
                    mIndQtyOD = 0: mPendingOD = 0
                    For n = Y To i
                        mIndQtyOD = mIndQtyOD + Val(Grid.TextMatrix(n, 8))
                        mPendingOD = mPendingOD + Val(Grid.TextMatrix(n, 10))
                        mPendingTotOD = mPendingTotOD + Val(Grid.TextMatrix(n, 10))
                        mIndTotQtyOD = mIndTotQtyOD + Val(Grid.TextMatrix(n, 8))
                    Next
                    Grid.TextMatrix(i, 8) = mIndQtyOD
                    Grid.TextMatrix(i, 10) = mPendingOD
                    Grid.TextMatrix(i, 1) = mOdThk
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                End If
                If mGrade <> mRs!SubTot1 And mGrade <> "" Then
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                    Grid.TextMatrix(i, 1) = mGrade
                    mIndQty = 0: mPending = 0
                    For n = x To i
                        mIndQty = mIndQty + Val(Grid.TextMatrix(n, 8))
                        mPending = mPending + Val(Grid.TextMatrix(n, 10))
                        mPendingTot = mPendingTot + Val(Grid.TextMatrix(n, 10))
                        mIndTotQty = mIndTotQty + Val(Grid.TextMatrix(n, 8))
                    Next
                    Grid.TextMatrix(i, 8) = mIndQty
                    Grid.TextMatrix(i, 10) = mPending
                    Grid.TextMatrix(i, 1) = mGrade
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                    Grid.TextMatrix(i, 1) = mRs!SubTot1
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                         Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    'i = i + 1
                    x = i
                    'Grid.Rows = Grid.Rows + 1
                End If
                If mOdThk <> mRs!SubTot2 And mOdThk <> "" Then
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                    Grid.TextMatrix(i, 1) = mRs!SubTot2
                    For n = 0 To Grid.Cols - 1
                        Grid.Col = n
                        Grid.Row = i
                        Grid.CellFontBold = True
                        Grid.CellBackColor = &HFFC0C0
                    Next
                    i = i + 1
                    Y = i
                    Grid.Rows = Grid.Rows + 1
                End If
                    
                    Grid.TextMatrix(i, 1) = mRs.Fields(0)
                    Grid.TextMatrix(i, 2) = mRs.Fields(1)
                    Grid.TextMatrix(i, 3) = mRs.Fields(2)
                    Grid.TextMatrix(i, 4) = mRs.Fields(3)
                    Grid.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, "", mRs.Fields(4))
                    Grid.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, "", mRs.Fields(5))
                    Grid.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, "", mRs.Fields(6))
                    Grid.TextMatrix(i, 8) = mRs.Fields(7)
                    Grid.TextMatrix(i, 9) = mRs.Fields(8)
                    Grid.TextMatrix(i, 10) = mRs.Fields(9)
                    Grid.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, "", mRs.Fields(10))
                    Grid.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, "", mRs.Fields(11))
                    Grid.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, "", mRs.Fields(12))
                    Grid.TextMatrix(i, 14) = Left(IIf(IsNull(mRs.Fields(13)) = True, "", mRs.Fields(13)), 10)
                    mGrade = mRs!SubTot1
                    mOdThk = mRs!SubTot2
                    i = i + 1
                    Grid.Rows = Grid.Rows + 1
                mRs.MoveNext
            Loop
        End If
        mRs.Close
    Else
        MsgBox "Report not found ", vbOKOnly + vbInformation
    End If
        
            If mOdThk <> "" Then
                            Grid.TextMatrix(i, 1) = mOdThk
                            mIndQtyOD = 0: mPendingOD = 0
                            For n = x To i
                                mIndQtyOD = mIndQtyOD + Val(Grid.TextMatrix(n, 8))
                                mPendingOD = mPendingOD + Val(Grid.TextMatrix(n, 10))
                                mPendingTotOD = mPendingTotOD + Val(Grid.TextMatrix(n, 10))
                                mIndTotQtyOD = mIndTotQtyOD + Val(Grid.TextMatrix(n, 8))
                            Next
                            Grid.TextMatrix(i, 8) = mIndQtyOD
                            Grid.TextMatrix(i, 10) = mPendingOD
                            For n = 0 To Grid.Cols - 1
                                Grid.Col = n
                                Grid.Row = i
                                Grid.CellFontBold = True
                                Grid.CellBackColor = &HFFC0C0
                            Next
            End If
        i = i + 1
        Grid.Rows = Grid.Rows + 1
            If mGrade <> "" Then
                            Grid.TextMatrix(i, 1) = mGrade
                            mIndQty = 0: mPending = 0
                            For n = x To i
                                mIndQty = mIndQty + Val(Grid.TextMatrix(n, 8))
                                mPending = mPending + Val(Grid.TextMatrix(n, 10))
                                mPendingTot = mPendingTot + Val(Grid.TextMatrix(n, 10))
                                mIndTotQty = mIndTotQty + Val(Grid.TextMatrix(n, 8))
                            Next
                            Grid.TextMatrix(i, 8) = mIndQty
                            Grid.TextMatrix(i, 10) = mPending
                            For n = 0 To Grid.Cols - 1
                                Grid.Col = n
                                Grid.Row = i
                                Grid.CellFontBold = True
                                Grid.CellBackColor = &HFFC0C0
                            Next
            End If
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    Grid.TextMatrix(i, 8) = mIndTotQtyOD
    Grid.TextMatrix(i, 10) = mPendingTotOD
    Grid.TextMatrix(i, 1) = "Sub Total"
    For n = 0 To Grid.Cols - 1
        Grid.Col = n
        Grid.Row = i
        Grid.CellFontBold = True
        Grid.CellBackColor = &HFFC0C0
    Next
    
    
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    Grid.TextMatrix(i, 8) = mIndTotQty
    Grid.TextMatrix(i, 10) = mPendingTot
    Grid.TextMatrix(i, 1) = "Grand Total"
    For n = 0 To Grid.Cols - 1
        Grid.Col = n
        Grid.Row = i
        Grid.CellFontBold = True
        Grid.CellBackColor = &HFFC0C0
    Next
    
    
    Grid.Visible = True
    Grid.Left = CmdOABook.Width + 500
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 2500
    Grid.ColWidth(3) = 2200
    Grid.ColWidth(4) = 1200
    Grid.ColWidth(5) = 2500
    Grid.ColWidth(13) = 1500
    Grid.ColWidth(14) = 2500
    Grid.ColWidth(2) = 0
    Grid.ColWidth(3) = 0
    
    Grid.Width = Screen.Width - 1000
    Grid.Height = Screen.Height - 1000
    Grid.Top = 0
    

End Sub

Private Sub CMDRMPEnding_Click()
    GridFittings.Visible = False: frmmain.StatusBar1.Panels(1).text = "Pending WO For RM"
    GridDom.Visible = False: GridPO.Visible = False
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim mOatype As String
    mYearCode = GetYearCode(Now)
    Gridsales.Clear
    GridOA.Clear
    GridOA.Rows = 2
    GridOA.Visible = False
    Grid.Visible = False
    GridOAProd.Clear
    GridOA.Visible = True
    
    Grid.Visible = False
    GridOAProd.Visible = False
    Gridsales.Visible = False
    GridHR.Visible = False
    GridDom.Visible = False
    GridFittings.Visible = False
    
    If FindValue("Select isnull(Name,'') from Sysobjects Where Name ='TmpRMPending'") <> "" Then
        CnnDatabase.Execute "Drop table TmpRMPending"
    End If
    If FindValue("Select isnull(Name,'') from Sysobjects Where Name ='TmpRMPending1'") <> "" Then
        CnnDatabase.Execute "Drop table TmpRMPending1"
    End If
    
    mStr = "SELECT WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl as Link1,WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Sno+WorkOrder.Srl as Link," _
        & "    RIGHT(Workorder.Woparent,6) AS OANO,Substring(Workorder.Woparent,23,5) AS OASNO,Workorder.Docdate, " _
        & "    Case when Isnull(ORDERSSTK.SNO,'')='' then Indentstk.Sno else Ordersstk.Sno End as Sno,WORKORDER.SRL,WORKORDER.SRL as DocNo," _
        & "    WORKORDER.CODE,MASTER.NAME AS PARTYNAME,WORKORDER.XOD,WORKORDER.XTHK,WORKORDER.XLENGTH," _
        & "   WORKORDER.XSPEC,WORKORDER.XNOI,WORKORDER.XGRADE,Workorder.Authorise," _
        & "    WORKORDER.PARTY,WORKORDER.QTY,WORKORDER.QTY2,case when isnull(ordersstk.Docdate,'')='' then Indentstk.Docdate Else Ordersstk.Docdate End as OADAte," _
        & "    IsNull(W.xOD,'') as ROD,IsNull(W.xTHK,'') as RTHK,IsNull(W.xGRADE,'') as RGRADE,IsNull(W.xLENGTH,'') as RLENGTH,W.Qty as RMQty," _
        & "    IsNull('OD '+W.xOD+' X Length '+W.xLength+' X Thickness '+W.xThickness,'') as Size" _
         & "     into TmpRMPending1 FROM WORKORDER    Left Outer JOIN ORDERSSTK ON" _
        & "    WORKORDER.Woparent = ORDERSSTK.YEARCODE + ORDERSSTK.Type + ORDERSSTK.Prefix + ORDERSSTK.SNO + ORDERSSTK.srl" _
        & "     LEFT OUTER JOIN Indentstk ON" _
        & "    WORKORDER.Woparent = IndentSTK.YEARCODE + IndentSTK.Type + IndentSTK.Prefix + IndentSTK.SNO + IndentSTK.srl" _
        & " LEFT OUTER JOIN MASTER ON ordersstk.PARTY = MASTER.CODE" _
         & "   Left Outer Join WorkOrderStk W On W.Branch=WorkOrder.Branch And W.YearCode=WorkOrder.YearCode And W.Type=WOrkOrder.Type And W.Prefix=WorkOrder.Prefix And W.Sno = WorkOrder.Sno And W.Srl=WorkORder.Srl" _
         & "    WHERE WORKORDER.TYPE ='WDK'  And Workorder.Docdate Between '01-Apr-2020' And Getdate()" _
         & "    And W.Qty>0 And Ordersstk.Pending > 0 and Ordersstk.Closeflag=0 and ordersstk.Cancflag=0"
    
    CnnDatabase.Execute mStr
    
    CnnDatabase.Execute "Select * into TmpRMPending from TmpRMPending1  Where Link not in (Select Wonumber From IndentStk Where Wonumber<>'')"
    
    CnnDatabase.Execute " Alter Table TmpRMPending Add Pending Money "
    
    CnnDatabase.Execute " Update TmpRMPending Set Pending =  isnull((select Isnull(Sum(Qty),0) from IndentStk where Wonumber=TmpRMPending.Link1 and " _
                & " xgrade = TmpRMPending.rgrade and xthk = TmpRMPending.rthk  and xod = TmpRMPending.rod  and xLength = TmpRMPending.rlength and qty>0),0)  "
    
    mStr = "Select OANo,OASno,DocNo as WONo,Sno as WOSno,Convert(varchar(10),Docdate,103) as WODate," _
                & " Convert(varchar(10),OADate,103) as OADate,Code,PartyName,xOd as OD,xThk as THK,xLength as Length,xGrade as Grade," _
                & " Round(Cast(Qty as money),2) as FinishQty,ROd as RMOD,Rthk as RMThk,RGrade as RMGrade,Rlength as RMLength,Round(Cast(RmQty as Money),2) as RMQty from nature001.dbo.TmpRMPending Where isnull(Pending,0)=0 and cast(Rlength as Money)>1.000 Order by Convert(datetime,Docdate,105),Docno,sno"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.FixedCols = 1
    'WONo    WOSno   WODate  OADate  Code    PartyName   OD  THK Length  Grade   FinishQty
    'RMOD    RMThk   RMGrade RMLength    RMQty
    GridOA.Cols = 19
    
    GridOA.TextMatrix(0, 1) = " "
    GridOA.TextMatrix(0, 2) = " "
    GridOA.TextMatrix(0, 3) = "."
    GridOA.TextMatrix(0, 4) = "."
    GridOA.TextMatrix(0, 5) = "."
    GridOA.TextMatrix(0, 6) = "."
    GridOA.TextMatrix(0, 7) = "."
    GridOA.TextMatrix(0, 8) = "."
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    
    GridOA.TextMatrix(0, 9) = "Finish"
    GridOA.TextMatrix(0, 10) = "Finish"
    GridOA.TextMatrix(0, 11) = "Finish"
    GridOA.TextMatrix(0, 12) = "Finish"
    GridOA.TextMatrix(0, 13) = "Finish"
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    
    
    GridOA.TextMatrix(0, 14) = "RM"
    GridOA.TextMatrix(0, 15) = "RM"
    GridOA.TextMatrix(0, 16) = "RM"
    GridOA.TextMatrix(0, 17) = "RM"
    GridOA.TextMatrix(0, 18) = "RM"
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    GridOA.Rows = 3
    GridOA.FixedRows = 2
    i = 1
    GridOA.Rows = GridOA.Rows + 1
    GridOA.TextMatrix(i, 1) = "OA No"
    GridOA.TextMatrix(i, 2) = "OA Sno"
    GridOA.TextMatrix(i, 3) = "WO No"
    GridOA.TextMatrix(i, 4) = "WO Sno"
    GridOA.TextMatrix(i, 5) = "WO Date"
    GridOA.TextMatrix(i, 6) = "OA Date"
    GridOA.TextMatrix(i, 7) = "Code"
    GridOA.TextMatrix(i, 8) = "Party Name"
    GridOA.TextMatrix(i, 9) = "OD"
    GridOA.TextMatrix(i, 10) = "THK"
    GridOA.TextMatrix(i, 11) = "Length"
    GridOA.TextMatrix(i, 12) = "Grade"
    GridOA.TextMatrix(i, 13) = "Finish Qty"
    'RMOD    RMThk   RMGrade RMLength    RMQty
    
    GridOA.TextMatrix(i, 14) = "OD"
    GridOA.TextMatrix(i, 15) = "THK"
    GridOA.TextMatrix(i, 16) = "Grade"
    GridOA.TextMatrix(i, 17) = "Length"
    GridOA.TextMatrix(i, 18) = "RM Qty"
    i = 2
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
       Do While mRs.EOF <> True
            GridOA.TextMatrix(i, 1) = mRs.Fields(0)
            GridOA.TextMatrix(i, 2) = mRs.Fields(1)
            GridOA.TextMatrix(i, 3) = mRs.Fields(2)
            GridOA.TextMatrix(i, 4) = mRs.Fields(3)
            GridOA.TextMatrix(i, 5) = mRs.Fields(4)
            GridOA.TextMatrix(i, 6) = mRs.Fields(5)
            GridOA.TextMatrix(i, 7) = mRs.Fields(6)
            GridOA.TextMatrix(i, 8) = mRs.Fields(7)
            GridOA.TextMatrix(i, 9) = mRs.Fields(8)
            GridOA.TextMatrix(i, 10) = mRs.Fields(9)
            GridOA.TextMatrix(i, 11) = mRs.Fields(10)
            GridOA.TextMatrix(i, 12) = mRs.Fields(11)
            GridOA.TextMatrix(i, 13) = mRs.Fields(12)
            GridOA.TextMatrix(i, 14) = mRs.Fields(13)
            GridOA.TextMatrix(i, 15) = mRs.Fields(14)
            GridOA.TextMatrix(i, 16) = mRs.Fields(15)
            GridOA.TextMatrix(i, 17) = mRs.Fields(16)
            GridOA.TextMatrix(i, 18) = mRs.Fields(17)
            i = i + 1
            GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
       Loop
    End If
    mRs.Close
    
    
'    For x = 0 To GridOA.Rows - 1
'        For i = 1 To GridOA.Cols - 1
'            GridOA.ColWidth(i) = TextWidth(GridOA.TextMatrix(x, i)) + 500
'        Next
'    Next
    GridOA.Left = CmdOABook.Width + 500
    GridOA.Height = FrmDashBoard.Height - 1000
    GridOA.Width = FrmDashBoard.Width - (700 + CmdOABook.Width)
    'GridOA.Rows = GridOA.Rows + 1
    GridOA.Rows = GridOA.Rows - 1
    mRow = GridOA.Rows - 1
    GridOA.Cols = 19
    GridOA.TextMatrix(mRow - 1, 1) = "TOTAL"
    GridOA.TextMatrix(mRow - 1, 13) = Round(Val(FindValue("Select isnull(Sum(Qty),0) from TmpRMPending Where isnull(Pending,0)=0  and Cast(Rlength as Money)>1.000 ")), 0)
    GridOA.TextMatrix(mRow - 1, 18) = Round(Val(FindValue("Select isnull(Sum(RMQty),0) from TmpRMPending Where isnull(Pending,0)=0  and Cast(Rlength as money)>1.000 ")), 0)
      For i = 1 To GridOA.Cols - 1
            GridOA.Col = i
            GridOA.Row = mRow - 1
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &HC0FFC0
           
      Next
      
      For i = 1 To GridOA.Rows - 1
            GridOA.Col = 12
            GridOA.Row = mRow - i
            GridOA.CellAlignment = vbLeftJustify
            GridOA.ColAlignment = vbLeftJustify
      Next
      
      For i = 1 To GridOA.Rows - 1
            GridOA.Col = 18
            GridOA.Row = mRow - i
            GridOA.ColAlignment = vbLeftJustify
            GridOA.CellAlignment = vbLeftJustify
      Next
      
      
    'GridOA.Rows = GridOA.Rows + 1
    GridOA.ColWidth(1) = 1000
    GridOA.ColWidth(2) = 800
    GridOA.ColWidth(3) = 1000
    GridOA.ColWidth(4) = 800
    GridOA.ColWidth(5) = 1200
    GridOA.ColWidth(6) = 1200
    GridOA.ColWidth(7) = 800
    GridOA.ColWidth(8) = 4000
    GridOA.ColWidth(9) = 800
    GridOA.ColWidth(10) = 800
    GridOA.ColWidth(11) = 800
    GridOA.ColWidth(12) = 1600
    GridOA.ColWidth(13) = 1300
    
    GridOA.ColWidth(14) = 800
    GridOA.ColWidth(15) = 800
    GridOA.ColWidth(16) = 1600
    GridOA.ColWidth(17) = 800
    GridOA.ColWidth(18) = 1300
    
    
    
    GridOA.FixedCols = 3
    'GridOA.FixedRows = 2
End Sub

Private Sub CmdSales_Click()
    Gridsales.Clear
    GridOAProd.Clear
    Gridsales.Rows = 2
    Gridsales.Clear
    GridDom.Clear
    GridDom.Rows = 2
    GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    GridFittings.Visible = False: GridHR.Visible = False:    frmmain.StatusBar1.Panels(1).text = "SALES"
    GridOA.Visible = True: GridPO.Visible = False
    GridOAProd.Visible = False
    GridDom.Visible = True
    Gridsales.Visible = True
    Gridsales.ScrollBars = flexScrollBarBoth
    Grid.Clear
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Gridsales.Clear
    GridOA.Clear
    Grid.Visible = False
    GridDom.Clear
    Dim mOatype As String
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in ('SAL','EXS') And YearCode = '" + mYearCode + "' And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0)"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Cols = 6
    Gridsales.Rows = 4
    Gridsales.FixedRows = 3
    Grid.Rows = 4
    Grid.FixedRows = 3
    Gridsales.Col = 0
    Gridsales.Row = 0
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 11
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridDots
    Grid.GridLinesFixed = flexGridDots
    
    Gridsales.Width = frmmain.Width - 600
  Dim i As Integer
    For i = 1 To 3
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Gridsales.TextMatrix(1, 2) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 3) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 4) = "CURRENT MONTH"
    Gridsales.TextMatrix(1, 5) = "CURRENT MONTH"
    Gridsales.Col = 2
    Gridsales.Row = 1
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(1) = True
    Gridsales.TextMatrix(2, 1) = " "
    Gridsales.TextMatrix(2, 2) = "Sales Qty"
    Gridsales.TextMatrix(2, 3) = "Value"
    
    Gridsales.TextMatrix(2, 4) = "Sales Qty"
    Gridsales.TextMatrix(2, 5) = "Value"
    Gridsales.Col = 4
    Gridsales.Row = 1
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    'GridSales.MergeCells = flexMergeFree
    'GridSales.MergeRow(1) = True
    For i = 3 To 4
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 2
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
    Next
    
    
    Gridsales.Rows = Gridsales.Rows + 1
    
    Gridsales.TextMatrix(1, 0) = "Sales"
    
    Gridsales.Col = 0
    Gridsales.Row = 3
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10
    Gridsales.CellForeColor = vbBlack
   
    Gridsales.FixedRows = 1
    Gridsales.GridLinesFixed = flexGridNone
    Grid.FixedRows = 1
    Grid.GridLinesFixed = flexGridNone
    
    
    
    
    
    
    'GridSales.Rows = GridSales.Rows + 1
    
    i = 4
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 1
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 2
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 3
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 4
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 5
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
     
             i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    Dim n As Integer, m As Integer
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next

    Gridsales.Height = Gridsales.Rows * 450
    For n = 1 To 4
        Gridsales.Col = n
        Gridsales.Row = i
        Gridsales.CellAlignment = flexAlignRightBottom
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    Dim Y As Integer
    For n = 3 To 3
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = vbGreen
        Next
    Next
    For n = 1 To 1
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = &HC0FFC0
        Next
    Next
    For n = 2 To 2
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = &HC0FFC0
        Next
    Next
    
    Gridsales.TextMatrix(3, 1) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(3, 2) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(3, 3) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(3, 4) = "EXPOERT & DOMESTIC"
    Gridsales.TextMatrix(3, 5) = "EXPOERT & DOMESTIC"
    Gridsales.Col = 1
    Gridsales.Row = 3
    Gridsales.CellAlignment = flexAlignCenterTop
    Gridsales.CellBackColor = vbGreen
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(3) = True
   
    Gridsales.Row = 1
    Gridsales.Col = 1
    Gridsales.CellBackColor = &HC0FFC0
    Gridsales.CellFontBold = True
            
    Gridsales.Rows = Gridsales.Rows - 1
    
    'Srinox Sales
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('SAL','EXS') And YearCode = '" + mYearCode + "'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0) And Party = '079114319'"
    Gridsales.Rows = 6
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(5, 1) = "Srinox"
            Gridsales.TextMatrix(5, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            Gridsales.TextMatrix(5, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(5, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(5, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mYearCode = GetYearCode(Now)
    
    For i = 1 To 5
        Gridsales.Col = i
        Gridsales.Row = 5
        Gridsales.CellBackColor = vbWhite
    Next
    
    i = 6
    Gridsales.Rows = 7
    Gridsales.FixedRows = 0
    Gridsales.FixedCols = 0
    Gridsales.Rows = Gridsales.Rows + 1
    mStr = "Select Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END as Code ,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('SAL','EXS') And YearCode = '" + mYearCode + "'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0) And Code Not IN (Select Code From Itemmaster I Where Grp  in ('100573')) Group By "
        mStr = mStr + "Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END  "
        mStr = mStr + " Order by Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END  desc"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
           Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
           Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
           Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
           Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
           Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
            Gridsales.Col = 1
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 2
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 3
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 4
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 5
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    
    'Fittings
    i = i + 1
    Gridsales.Rows = Gridsales.Rows + 1
    mStr = "Select 'Fittings',Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('SAL','EXS') And YearCode = '" + mYearCode + "'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0) And Code IN (Select Code From Itemmaster I Where Grp in ('100573')) "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
           Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
           Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
           Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
           Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
           Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Gridsales.Col = 1
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 2
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 3
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 4
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            Gridsales.Col = 5
            Gridsales.Row = i
            Gridsales.BackColor = vbWhite
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    m = 0
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    Gridsales.Height = Gridsales.Rows * 500
    
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridNone
    
    Gridsales.Width = frmmain.Width - 600
        
    
    
    m = 0
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1700
    Next
    
    Gridsales.Width = m
    
    
    GridDom.Height = GridDom.Rows * 500
    
    GridDom.Cols = 6
    
    Gridsales.ColWidth(0) = 0
    GridDom.ColWidth(0) = 0
    Gridsales.Left = 100
    GridDom.Left = 100
    
    
    GridOA.Cols = 8
    GridOA.Rows = 4
    GridOA.FixedRows = 1
    GridOA.Col = 0
    GridOA.Row = 0
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 11
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontName = "Tahoma"
    GridOA.CellFontUnderline = True
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridDots
    'grid.GridLinesFixed = fl
    'GridOA.Width = frmmain.Width - 600
    GridOA.Width = GridDom.Width
    GridOA.Left = GridDom.Width
    GridOA.Top = GridDom.Top
    GridOA.Cols = GridDom.Cols
    'Dim i As Integer
    
    
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    GridOA.TextMatrix(1, 2) = "CURRENT YEAR"
    GridOA.TextMatrix(1, 3) = "CURRENT YEAR"
    GridOA.TextMatrix(1, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 5) = "CURRENT MONTH"
    GridOA.Col = 2
    GridOA.Row = 1
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(1) = True
    
    
    GridOA.TextMatrix(2, 1) = "Code"
    GridOA.TextMatrix(2, 2) = "Sales Qty"
    GridOA.TextMatrix(2, 3) = "Value"
    
    
    GridOA.TextMatrix(2, 4) = "Sales Qty"
    GridOA.TextMatrix(2, 5) = "Value"
    
     
    
    GridOA.Row = 2
    GridOA.Col = 1
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    GridOA.Col = 2
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    GridOA.Col = 3
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    GridOA.Col = 4
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    GridOA.Col = 5
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 2
    
    
    GridOA.TextMatrix(3, 1) = "EXPORT "
    GridOA.TextMatrix(3, 2) = "EXPORT "
    GridOA.TextMatrix(3, 3) = "EXPORT "
    GridOA.TextMatrix(3, 4) = "EXPORT "
    GridOA.TextMatrix(3, 5) = "EXPORT "
    GridOA.TextMatrix(3, 0) = "-"
    GridOA.MergeRow(3) = True
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 3
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    GridOA.Col = 4
    GridOA.Row = 1
    GridOA.CellForeColor = vbBlack
    GridOA.CellBackColor = &HC0FFC0
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(1) = True
    
    For i = 4 To 5
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    
    
    For i = 1 To GridOA.Cols - 1
        GridOA.Col = i
        GridOA.Row = 2
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 8
        GridOA.CellForeColor = vbBlack
    Next
    GridOA.Rows = GridOA.Rows + 1
    GridOA.Col = 0
    GridOA.Row = 3
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 10
    GridOA.CellForeColor = vbBlack
    GridOA.FixedRows = 1
    GridOA.GridLinesFixed = flexGridNone
    GridDom.Visible = True
    
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('EXS') And YearCode = '" + mYearCode + "'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0)"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    GridOA.Width = frmmain.Width - 600
    GridOA.Rows = 8
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOA.Rows = 24
    GridOA.Top = Gridsales.Top
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(4, 1) = "TOTAL"
            GridOA.Row = 4
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 4
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 4
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 4
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 4
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(4, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(4, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(4, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(4, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mStr = "Select 'Srinox' as P, Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('EXS') And YearCode = '" + mYearCode + "'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0) and Party ='079114319'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    For i = 5 To 15
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = i
            GridOA.CellBackColor = vbWhite
        Next
    Next
    i = 5
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = mRs.Fields(0)
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    mStr = "Select Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END as Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('EXS') And YearCode='" + mYearCode + "'  And Unit<>'OTH'  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0) And Code Not in (Select Code From Itemmaster Where GRP in ('100573')) Group By  "
    mStr = mStr + " Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END "
    mStr = mStr + " Order By Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END Desc"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = mRs.Fields(0)
                GridOA.TextMatrix(i, 2) = mRs.Fields(1)
                GridOA.TextMatrix(i, 3) = mRs.Fields(2)
                GridOA.TextMatrix(i, 4) = mRs.Fields(3)
                GridOA.TextMatrix(i, 5) = mRs.Fields(4)
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    'Fittings
    i = i + 1
    mStr = "Select 'Fittings',Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('EXS') And YearCode='" + mYearCode + "'   And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0) And Code in (Select Code From Itemmaster Where GRP  in ('100573')) "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = mRs.Fields(0)
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    
    For i = 1 To 5
        Grid.Col = i
        Grid.Row = 1
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = &HC0FFC0
        Grid.Gridlines = flexGridFlat
    Next
    Grid.TextMatrix(1, 2) = "CURRENT YEAR"
    Grid.TextMatrix(1, 3) = "CURRENT YEAR"
    Grid.TextMatrix(1, 4) = "CURRENT MONTH"
    Grid.TextMatrix(1, 5) = "CURRENT MONTH"
    Grid.Col = 2
    Grid.Row = 1
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(1) = True
    Grid.TextMatrix(2, 1) = "Code"
    Grid.TextMatrix(2, 2) = "Sales Qty"
    Grid.TextMatrix(2, 3) = "Value"
    Grid.TextMatrix(2, 4) = "Sales Qty"
    Grid.TextMatrix(2, 5) = "Value"
    For n = 1 To 5
        Grid.Col = n
        Grid.Row = 2
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = &HC0FFC0
    Next
    
    i = 3
    Grid.Cols = 6: Grid.Rows = 4
    Grid.TextMatrix(i, 1) = "DOMESTIC "
    Grid.TextMatrix(i, 2) = "DOMESTIC "
    Grid.TextMatrix(i, 3) = "DOMESTIC "
    Grid.TextMatrix(i, 4) = "DOMESTIC "
    Grid.TextMatrix(i, 5) = "DOMESTIC "
    Grid.TextMatrix(i, 0) = "-"
    Grid.MergeRow(3) = True
    For n = 1 To 5
        Grid.Col = n
        Grid.Row = i
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = vbGreen
    Next
    GridDom.FixedRows = 1
    GridDom.GridLinesFixed = flexGridNone
    
     For n = 1 To 5
        Grid.Col = n
        Grid.Row = 0
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = vbWhite
    Next
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('SAL') And YearCode = '" + mYearCode + "'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL') And TotQty<>0)"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Grid.TextMatrix(i, 1) = "TOTAL"
            Grid.Row = i
            Grid.Col = 1
            Grid.CellBackColor = &H8000000F
            Grid.CellFontBold = True
            Grid.Row = i
            Grid.Col = 2
            Grid.CellBackColor = &H8000000F
            Grid.CellFontBold = True
            Grid.Row = i
            Grid.Col = 3
            Grid.CellFontBold = True
            Grid.CellBackColor = &H8000000F
            Grid.Row = i
            Grid.Col = 4
            Grid.CellFontBold = True
            Grid.CellBackColor = &H8000000F
            Grid.Row = i
            Grid.Col = 5
            Grid.CellFontBold = True
            Grid.CellBackColor = &H8000000F
            Grid.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            Grid.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Grid.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Grid.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close

    mStr = "Select Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END as Code,Round(Sum(abs(Case when Qtyexc= 0 then Qty else Qtyexc End )),0) as Qty,Round(Sum(Abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(case When Qtyexc = 0 then Qty else Qtyexc End) Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type ='SAL' And YearCode='" + mYearCode + "'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL') And TotQty<>0) And  Code Not in (Select Code From Itemmaster Where GRP  in ('100573')) Group by "
    mStr = mStr + " Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END"
    mStr = mStr + " Order By Case When Code in ('SSESP','SSEST','SSSET') Then 'E.P.SEAMLESS' Else (Case When Code in ('SSWT','SSPW','SSUW') then 'WELDED' Else (Case When Code in ('SSWET') then 'E.P.WELDED' Else (Case When Code Like 'SSFC%' then 'FLANGES' Else Code End) End)END)END Desc"

    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Grid.TextMatrix(i, 1) = mRs.Fields(0)
                Grid.TextMatrix(i, 2) = mRs.Fields(1)
                Grid.TextMatrix(i, 3) = mRs.Fields(2)
                Grid.TextMatrix(i, 4) = mRs.Fields(3)
                Grid.TextMatrix(i, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
                   For m = 1 To 5
                        Grid.Col = m
                        Grid.Row = i
                        Grid.CellBackColor = vbWhite
                        Grid.CellFontBold = False
                   Next
                i = i + 1
                Grid.Rows = Grid.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    'Fittings
    mStr = "Select 'Fittings',Round(Sum(abs(Case when Qtyexc= 0 then Qty else Qtyexc End )),0) as Qty,Round(Sum(Abs(Taxable)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(case When Qtyexc = 0 then Qty else Qtyexc End) Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Taxable) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  SubType ='RS' And YearCode='" + mYearCode + "'  And Unit<>'OTH' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And SubType in ('RS') And TotQty<>0) And  Code in (Select Code From Itemmaster Where GRP in ('100573')) "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
        For m = 1 To 5
            Grid.Col = m
            Grid.Row = i
            Grid.CellBackColor = vbWhite
            Grid.CellFontBold = False
        Next
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Grid.TextMatrix(i, 1) = mRs.Fields(0)
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Grid.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                   For m = 1 To 5
                        Grid.Col = m
                        Grid.Row = i
                        Grid.CellBackColor = vbWhite
                        Grid.CellFontBold = False
                   Next
                i = i + 1
                Grid.Rows = Grid.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    Grid.Visible = True
    GridOA.Rows = i
    Grid.Top = 0
    GridOA.Rows = GridOA.Rows - 3
    Grid.ColWidth(0) = 0
    GridOA.Width = m + 500
    GridOA.Height = Me.Height
    GridOA.Top = 0
    Gridsales.Top = 0
    GridOA.Left = CmdOABook.Width + 500
    Gridsales.ColWidth(0) = 0
    GridOA.ColWidth(0) = 0
    Grid.Left = GridOA.Width + CmdOABook.Width + 500
    Grid.Rows = Grid.Rows - 1
    Grid.Height = Grid.Rows * 453
    Grid.Width = GridOA.Cols * 1200
    Gridsales.Left = GridOA.Width + Grid.Width + CmdOABook.Width + 900
    Gridsales.Height = Gridsales.Rows * 450
    Gridsales.FixedRows = 1
    GridDom.Visible = False
    Gridsales.Width = GridOA.Width
    Gridsales.FixedCols = 1
    GridOA.ScrollBars = flexScrollBarBoth
    Grid.ScrollBars = flexScrollBarBoth
    Grid.Rows = Gridsales.Rows
    GridOA.Rows = Gridsales.Rows
    GridOA.Height = Gridsales.Height + 100
    Grid.Height = Gridsales.Height + 100
    getwidthSales
End Sub


Private Sub CmdOAPending_Click()
    GridFittings.Clear
    Gridsales.Clear
    GridOAProd.Clear
    GridDom.Clear
    Gridsales.Visible = True
    GridFittings.Visible = False
    GridHR.Visible = False
    GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    frmmain.StatusBar1.Panels(1).text = "ORDER PENDING"
    GridDom.Visible = True
    GridOA.Visible = True:      Grid.Visible = False:    Gridsales.ScrollBars = flexScrollBarBoth:    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String:     mYearCode = GetYearCode(Now)
    Dim mOatype As String
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = "   Select   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Round(Pending,0)*Rate,0)) as PendingOAAmt," _
             & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
             & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate())Then Abs(round(Pending,0)*rate) Else 0 End),0) as CurrMonamt " _
             & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
             & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
             & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
             & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
             & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 And Ordersstk.Code not in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573')) "

    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Clear
    GridOA.Clear
    GridOAProd.Clear
    Gridsales.Cols = 6
    Gridsales.Rows = 4
    
    Gridsales.Rows = 4
    Gridsales.FixedRows = 3
    Gridsales.Col = 0
    Gridsales.Row = 0
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 11
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Dim i As Integer
    For i = 1 To 3
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Gridsales.TextMatrix(0, 1) = "CURRENT YEAR"
    Gridsales.TextMatrix(0, 2) = "CURRENT YEAR"
    Gridsales.TextMatrix(0, 3) = "CURRENT YEAR"
    Gridsales.Col = 2
    Gridsales.Row = 0
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(0) = True
    
    Gridsales.TextMatrix(1, 1) = " "
    Gridsales.TextMatrix(1, 2) = "Qty"
    Gridsales.TextMatrix(1, 3) = "Value"
    Gridsales.TextMatrix(1, 4) = "Qty"
    Gridsales.TextMatrix(1, 5) = "Value"
    Gridsales.TextMatrix(0, 4) = "CURRENT MONTH"
    Gridsales.TextMatrix(0, 5) = "CURRENT MONTH"
    Gridsales.Col = 4
    Gridsales.Row = 0
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(0) = True
    For i = 3 To 4
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
    Next
    For i = 0 To 1
        Gridsales.Row = i
        Gridsales.Col = 0
        Gridsales.CellBackColor = vbWhite
        Gridsales.Col = 1
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 2
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 3
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 4
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 5
        Gridsales.CellBackColor = &HC0FFC0
    Next
    
    Gridsales.FixedRows = 0
    Gridsales.Rows = Gridsales.Rows + 1
    Gridsales.TextMatrix(1, 0) = "Order Booking"
    Gridsales.Col = 0
    Gridsales.Row = 2
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10
    Gridsales.CellForeColor = vbBlack
    Gridsales.GridLinesFixed = flexGridNone
    
    i = 3
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mPending = mPending + IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            mVal = mVal + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            mPendingCurrMonth = mPendingCurrMonth + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            mValCurrMonth = mValCurrMonth + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 1
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 2
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 3
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 4
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 5
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
             i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    Dim n As Integer, m As Integer
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    Gridsales.Height = Gridsales.Rows * 450
    For n = 1 To 4
        Gridsales.Col = n
        Gridsales.Row = i
        Gridsales.CellAlignment = flexAlignRightBottom
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Dim Y As Integer
    
    Gridsales.TextMatrix(2, 1) = "EXPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 2) = "EXPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 3) = "EXPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 4) = "EXPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 5) = "EXPORT & DOMESTIC"
    
    Gridsales.Col = 1
    Gridsales.Row = 2
    Gridsales.CellAlignment = flexAlignCenterTop
    Gridsales.CellBackColor = vbGreen
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(2) = True
    Gridsales.Rows = Gridsales.Rows - 1
    mYearCode = GetYearCode(Now)
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    
    
    mStr = " Select   Ordersstk.Code, Sum(Round(Pending,0)) as PendingQty,Sum(Round(Round(Pending,0)*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Round(Pending,0)*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 And Ordersstk.Code not in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573'))  Group By Ordersstk.Code"
    
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Gridsales.GridLinesFixed = flexGridNone
    Gridsales.Width = frmmain.Width - 600
    i = 4
    mPending = 0: mPending = 0: mVal = 0: mValPending = 0
    mPendingCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
    Gridsales.Rows = 10
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                Gridsales.TextMatrix(4, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(4, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(4, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(4, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                Gridsales.TextMatrix(5, 2) = Val(Gridsales.TextMatrix(5, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(5, 3) = Val(Gridsales.TextMatrix(5, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(5, 4) = Val(Gridsales.TextMatrix(5, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(5, 5) = Val(Gridsales.TextMatrix(5, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSBS" Then
                Gridsales.TextMatrix(6, 2) = Val(Gridsales.TextMatrix(6, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(6, 3) = Val(Gridsales.TextMatrix(6, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(6, 4) = Val(Gridsales.TextMatrix(6, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(6, 5) = Val(Gridsales.TextMatrix(6, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSSET" Or mRs.Fields(0) = "SSEST" Then
                Gridsales.TextMatrix(7, 2) = Val(Gridsales.TextMatrix(7, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(7, 3) = Val(Gridsales.TextMatrix(7, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(7, 4) = Val(Gridsales.TextMatrix(7, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(7, 5) = Val(Gridsales.TextMatrix(7, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSWET" Then
                Gridsales.TextMatrix(8, 2) = Val(Gridsales.TextMatrix(8, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(8, 3) = Val(Gridsales.TextMatrix(8, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(8, 4) = Val(Gridsales.TextMatrix(8, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(8, 5) = Val(Gridsales.TextMatrix(8, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Then
                Gridsales.TextMatrix(9, 2) = Val(Gridsales.TextMatrix(9, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(9, 3) = Val(Gridsales.TextMatrix(9, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(9, 4) = Val(Gridsales.TextMatrix(9, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(9, 5) = Val(Gridsales.TextMatrix(9, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
                Gridsales.TextMatrix(4, 1) = "SSPS"
                Gridsales.TextMatrix(5, 1) = "SSTS & SSUS"
                Gridsales.TextMatrix(6, 1) = "SSBS"
                Gridsales.TextMatrix(7, 1) = "E.P. SEAMLESS"
                Gridsales.TextMatrix(8, 1) = "E.P. WELDED"
                Gridsales.TextMatrix(9, 1) = "WELDED"
    
    
    Gridsales.Height = Gridsales.Rows * 500
    Gridsales.Rows = Gridsales.Rows + 1
    i = Gridsales.Rows - 1
    'Flanges
    mStr = " Select  case when Ordersstk.Code like 'SSFC%' Then 'Flanges' else '' End as Code, Sum(Round(Pending,0)) as PendingQty,Sum(Round(Round(Pending,0)*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Round(Pending,0)*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 And Ordersstk.Code like 'SSFC%'  Group By Ordersstk.Code"
    
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
   If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "FLANGES"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
   Else
    Gridsales.TextMatrix(i, 1) = "FLANGES"
   End If
   mRs.Close
   
   Gridsales.Rows = Gridsales.Rows + 1
   i = i + 1
    
    '10
    mOatype = ReadFile1(App.Path + "\TfatOAType10.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
  '  i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "10"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
            Gridsales.TextMatrix(i, 1) = "10"
    End If
    mRs.Close
  
    
    '11
    mOatype = ReadFile1(App.Path + "\TfatOAType11.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "11"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
            Gridsales.TextMatrix(i, 1) = "11"
    End If
    mRs.Close
  
    '20
    mOatype = ReadFile1(App.Path + "\TfatOAType20.inf")
    mStr = "   Select '',Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
         & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
         & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "20"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
           Gridsales.TextMatrix(i, 1) = "20"
    End If
    mRs.Close
'24
    mOatype = ReadFile1(App.Path + "\TfatOAType24.inf")
    mStr = "   Select '',Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
         & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
         & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "24"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
           Gridsales.TextMatrix(i, 1) = "24"
    End If
    mRs.Close

    '40
    mOatype = ReadFile1(App.Path + "\TfatOAType40.inf")
    mStr = "   Select ' ' ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "40"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
        Gridsales.TextMatrix(i, 1) = "40"
    End If
    mRs.Close
    
     '42
     Gridsales.Rows = Gridsales.Rows + 1
     i = i + 1
     mOatype = ReadFile1(App.Path + "\TfatOAType42.inf")
     mStr = "   Select  '',  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
     mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
     If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "42"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    '44
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOAType44.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "44"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
        Gridsales.TextMatrix(i, 1) = "44"
    End If
    mRs.Close
  
    '60
    mOatype = ReadFile1(App.Path + "\TfatOAType60.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 and ordersstk.Code like 'SSFC%'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "60"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
    Gridsales.TextMatrix(i, 1) = "60"
    End If
    mRs.Close
    
    '61
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOAType61.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  and ordersstk.Code like 'SSFC%'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "61"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
    Gridsales.TextMatrix(i, 1) = "61"
    End If
    mRs.Close
    '70
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOAType70.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "70"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
    Gridsales.TextMatrix(i, 1) = "70"
    End If
    mRs.Close
    
    '71
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOAType71.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "71"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
    Gridsales.TextMatrix(i, 1) = "71"
    End If
    mRs.Close
    '72
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOAType72.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "72"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
    Gridsales.TextMatrix(i, 1) = "72"
    End If
    mRs.Close
    '73
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOAType73.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "73"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
    Else
    Gridsales.TextMatrix(i, 1) = "73"
    End If
    mRs.Close
    'Srinox
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And Party = '079114319'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "Srinox"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    '32
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select Ordersstk.xOd ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSWET','SSSET','SSWT','SSPW','SSUW') Group By Xod"
    
    CnnDatabase.Execute mStr
    
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select ' ',Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAmt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=32.00"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "32 & Below"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    '61 And Below
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select Ordersstk.xOd ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSWET','SSSET','SSWT','SSPW','SSUW') Group By Xod"
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select ' ',Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAmt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=61.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = "61 & Below"
                Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                Gridsales.Col = 1
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 2
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 3
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 4
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
                Gridsales.Col = 5
                Gridsales.Row = i
                Gridsales.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    GetPendingOAExport
    GetPending3261
    m = 0
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1710
    Next
    Gridsales.Width = m
    Gridsales.Height = Gridsales.Rows * 500
    Gridsales.Cols = 6
   
   m = 0
   For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1710
   Next
   GridOA.Width = m
   m = 0
   For n = 1 To GridDom.Cols - 1
        GridDom.ColWidth(n) = 1700
        m = m + 1780
   Next
   GridDom.Width = m
   Gridsales.Width = m
   GridOA.Width = m
   Gridsales.Height = Gridsales.Rows * 400
   Gridsales.Height = Gridsales.Height + (4 * 400)
   GridOA.Height = Gridsales.Height
   GridDom.Height = Gridsales.Height
   GridPO.Top = Gridsales.Height + 300
   Grid.Top = GridPO.Top
   GridFittings.Top = Grid.Top
   
   If Val(Screen.Height) < Val(GridPO.Top) Then
        GridDom.Height = Screen.Height - (GridPO.Height + 400)
        Gridsales.Height = Screen.Height - (GridPO.Height + 400)
        GridOA.Height = Screen.Height - (GridPO.Height + 400)
   Else
       GridDom.Height = Screen.Height - (GridPO.Height + 400)
       Gridsales.Height = Screen.Height - (GridPO.Height + 400)
       GridOA.Height = Screen.Height - (GridPO.Height + 400)
   End If
   Gridsales.ScrollBars = flexScrollBarBoth
   GridDom.ScrollBars = flexScrollBarBoth
   GridOA.ScrollBars = flexScrollBarBoth

   
End Sub
Private Function GetPendingOAExport()
    'EXPORT OA
    Dim mRs As New ADODB.Recordset
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    Gridsales.ColWidth(0) = 0
    GridOAProd.Visible = False
    Gridsales.Left = 100
    GridOA.Cols = 8
    GridOA.Rows = 4
    GridOA.FixedRows = 1
    GridOA.Col = 0
    GridOA.Row = 0
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 11
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontName = "Tahoma"
    GridOA.CellFontUnderline = True
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.Width = Gridsales.Width
    GridOA.Top = 0
    GridOA.Cols = Gridsales.Cols
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    GridOA.TextMatrix(0, 1) = "AS ON DATE"
    GridOA.TextMatrix(0, 2) = "AS ON DATE"
    GridOA.TextMatrix(0, 3) = "AS ON DATE"
    GridOA.Col = 2
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    
    
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    
    
    GridOA.TextMatrix(1, 1) = "Code"
    GridOA.TextMatrix(1, 2) = "Pending"
    GridOA.TextMatrix(1, 3) = "Value"
    
    GridOA.TextMatrix(0, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(0, 5) = "CURRENT MONTH"
    
    GridOA.TextMatrix(1, 4) = "Pending"
    GridOA.TextMatrix(1, 5) = "Value"
    
     
    
    GridOA.Row = 1
    GridOA.Col = 1
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 2
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 3
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 4
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 5
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    
    
    GridOA.TextMatrix(2, 1) = "EXPORT "
    GridOA.TextMatrix(2, 2) = "EXPORT "
    GridOA.TextMatrix(2, 3) = "EXPORT "
    GridOA.TextMatrix(2, 4) = "EXPORT "
    GridOA.TextMatrix(2, 5) = "EXPORT "
    
    GridOA.TextMatrix(2, 0) = "-"
    GridOA.MergeRow(2) = True
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 2
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    
    
    
    GridOA.Col = 4
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellBackColor = &HC0FFC0
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    
    For i = 4 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    
    
    For i = 1 To GridOA.Cols - 1
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 8
        GridOA.CellForeColor = vbBlack
    Next
    
    
    GridOA.Rows = GridOA.Rows + 1
    
    
    GridOA.Col = 0
    GridOA.Row = 2
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 10
    GridOA.CellForeColor = vbBlack
   
    GridOA.FixedRows = 1
    GridOA.GridLinesFixed = flexGridNone
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And Ordersstk.Code not in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573'))"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    GridOA.Width = frmmain.Width - 600
  '  GridOA.Rows = 28
    GridOA.Top = Gridsales.Top
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(3, 1) = "TOTAL"
            GridOA.Row = 3
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(3, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(3, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(3, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(3, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mStr = "   Select  Ordersstk.Code,  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And Ordersstk.code not in (Select code from itemmaster where grp in ('100573')) Group By Ordersstk.Code "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    
    GridOA.Rows = 10
    GridOA.TextMatrix(4, 1) = "SSPS"
    GridOA.TextMatrix(5, 1) = "SSTS & SSUS"
    GridOA.TextMatrix(6, 1) = "SSBS"
    GridOA.TextMatrix(7, 1) = "E.P.SEAMLESS"
    GridOA.TextMatrix(8, 1) = "E.P.WELDED"
    GridOA.TextMatrix(9, 1) = "WELDED"
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOA.TextMatrix(4, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(4, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(4, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(4, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOA.TextMatrix(5, 2) = Val(GridOA.TextMatrix(5, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(5, 3) = Val(GridOA.TextMatrix(5, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(5, 4) = Val(GridOA.TextMatrix(5, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(5, 5) = Val(GridOA.TextMatrix(5, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSBS" Then
                
                GridOA.TextMatrix(6, 2) = Val(GridOA.TextMatrix(6, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(6, 3) = Val(GridOA.TextMatrix(6, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(6, 4) = Val(GridOA.TextMatrix(6, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(6, 5) = Val(GridOA.TextMatrix(6, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSSET" Or mRs.Fields(0) = "SSEST" Then
                
                GridOA.TextMatrix(7, 2) = Val(GridOA.TextMatrix(7, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(7, 3) = Val(GridOA.TextMatrix(7, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(7, 4) = Val(GridOA.TextMatrix(7, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(7, 5) = Val(GridOA.TextMatrix(7, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
             ElseIf mRs.Fields(0) = "SSWET" Then
                GridOA.TextMatrix(8, 2) = Val(GridOA.TextMatrix(8, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(8, 3) = Val(GridOA.TextMatrix(8, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(8, 4) = Val(GridOA.TextMatrix(8, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(8, 5) = Val(GridOA.TextMatrix(8, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Then
                GridOA.TextMatrix(9, 2) = Val(GridOA.TextMatrix(9, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(9, 3) = Val(GridOA.TextMatrix(9, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(9, 4) = Val(GridOA.TextMatrix(9, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(9, 5) = Val(GridOA.TextMatrix(9, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    'FLanges
    
    i = 10
    GridOA.Rows = GridOA.Rows + 1
    mStr = "   Select  Case When Ordersstk.Code like 'SSFC%' Then 'Flanges' Else '' ENd as Code,  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And Ordersstk.code Like 'SSFC%' Group By Ordersstk.Code "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
                GridOA.TextMatrix(i, 1) = "FLANGES"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
    Else
                GridOA.TextMatrix(i, 1) = "FLANGES"
    
    End If
    mRs.Close
    '10
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp10.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    'i = 10
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "10"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "10"
    End If
    mRs.Close
    '11
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp11.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 And Ordersstk.Code in (Select Code From Itemmaster Where Grp in ('100573'))"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "11"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(i, 1) = "11"
    End If
    mRs.Close
    '20
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp20.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 And Ordersstk.Code in (Select Code From Itemmaster Where Grp in ('100573'))"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "20"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridOA.TextMatrix(i, 1) = "20"
    End If
    mRs.Close
    
    '24
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp24.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 And Ordersstk.Code in (Select Code From Itemmaster Where Grp in ('100573'))"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "24"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
    GridOA.TextMatrix(i, 1) = "24"
    End If
    mRs.Close
    
    '40 export
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp40.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "40"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "40"
    End If
    mRs.Close
    '42
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp42.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "42"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
        GridOA.TextMatrix(i, 1) = "42"
    End If
    mRs.Close
    
    '44
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp44.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "44"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "44"
    End If
    mRs.Close
    
    '60
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp60.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  and ordersstk.Code like 'SSFC%'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "60"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                    GridOA.TextMatrix(i, 1) = "60"
    
    End If
    mRs.Close
        
    '61
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp61.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  and ordersstk.Code like 'SSFC%'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "61"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "61"
    End If
    mRs.Close
    '70
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp70.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "70"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "70"
    End If
    mRs.Close
    
    '71
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp71.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "71"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "71"
    End If
    mRs.Close
    '72
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp72.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "72"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "72"
    End If
    mRs.Close
    '73
    mOatype = ReadFile1(App.Path + "\TfatOaTypeExp73.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "73"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "73"
    End If
    mRs.Close
    
    'Srinox
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And Party = '079114319'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "Srinox "
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "Srinox"
    
    End If
    mRs.Close
    
    '32 Size
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select    Ordersstk.xOd,Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
         & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())   And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
         & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1   And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSWET','SSSET','SSWT','SSPW','SSUW') Group By Ordersstk.xOd "

    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
   
    mStr = "Select Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAMt,Sum(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOD Where  isnull(cast(xod as money),0) <=32.00"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "32 & Below"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridOA.TextMatrix(i, 1) = "32 & Below"
    End If
    mRs.Close
    '61 Size
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select    Ordersstk.xOd,Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
         & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
         & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1   And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSWET','SSSET','SSWT','SSPW','SSUW') group By xOd "

    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
   
    mStr = "Select Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAMt,Sum(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOD Where  isnull(cast(xod as money),0) <=61.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = GridOA.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "61 & Below"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                    GridOA.TextMatrix(i, 1) = "61 & Below"
    
    End If
    mRs.Close
    For i = 5 To 15
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = i
            GridOA.CellBackColor = vbWhite
        Next
    Next
    Gridsales.Rows = 27
   GridDom.Rows = 27
   GridOA.Rows = 27
   GridDom.Width = m
   Gridsales.Height = Gridsales.Rows * 400
   'Gridsales.Height = Gridsales.Height + (4 * 370)
   GridDom.Height = Gridsales.Height
   GridOA.Height = Gridsales.Height
   GridPO.Top = Gridsales.Height + 300
   Grid.Top = GridPO.Top
   GridFittings.Top = Grid.Top
End Function

Private Sub Command1_Click()

End Sub

Private Sub CmdMonthlyOABook_Click()
    GridPO.Visible = False: GridFittings.Visible = False: GridHR.Visible = False: frmmain.StatusBar1.Panels(1).text = "ORDER BOOKING (MONTHLY)"
    GridDom.Visible = False
    Gridsales.Visible = True
    Dim mRs As New ADODB.Recordset, mOatype As String
    Dim mYearCode As String
    mYearCode = GetYearCode(Now):      Gridsales.Clear:     GridOA.Clear: GridOA.Visible = False: Grid.Visible = False: GridOAProd.Clear
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
     mStr = " Select 'Total' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And cancflag = 0  And Subtype = 'OS' And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Cols = 28:     Gridsales.Rows = 4:    Gridsales.FixedRows = 3:     Gridsales.Col = 0
    Gridsales.Row = 0:    Gridsales.CellFontBold = True:    Gridsales.CellFontSize = 11:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontName = "Tahoma":    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600:    Gridsales.RowHeight(0) = 450: Gridsales.GridLinesFixed = flexGridDots: Gridsales.Width = frmmain.Width - 600
    Dim i As Integer
    For i = 1 To 3
        Gridsales.Col = i:        Gridsales.Row = 1:        Gridsales.CellAlignment = flexAlignCenterTop: Gridsales.CellFontBold = True:   Gridsales.CellFontSize = 9
    Next
    Dim z As Integer
    z = 1
    For z = 1 To 27
        Gridsales.TextMatrix(1, z) = "CURRENT YEAR"
    Next
    Gridsales.Col = 2:    Gridsales.Row = 1:     Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(1) = True:    Gridsales.TextMatrix(2, 2) = "Total"
    Gridsales.TextMatrix(2, 3) = "Total":    Gridsales.Col = 2:      Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True:    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(2) = True
    Gridsales.TextMatrix(3, 2) = "Qty":     Gridsales.TextMatrix(3, 3) = "Value"
    Gridsales.TextMatrix(2, 4) = "April":    Gridsales.TextMatrix(2, 5) = "April":    Gridsales.Col = 4
    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack: Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(2) = True:
    Gridsales.TextMatrix(3, 4) = "Qty":      Gridsales.TextMatrix(3, 5) = "Value":    Gridsales.TextMatrix(2, 6) = "May"
    Gridsales.TextMatrix(2, 7) = "May": Gridsales.Col = 6:    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 8) = "June":    Gridsales.TextMatrix(2, 9) = "June":     Gridsales.Col = 8:      Gridsales.Row = 2:     Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True:    Gridsales.TextMatrix(2, 10) = "July":    Gridsales.TextMatrix(2, 11) = "July": Gridsales.Col = 10
    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True:     Gridsales.TextMatrix(2, 12) = "August"
    Gridsales.TextMatrix(2, 13) = "August": Gridsales.Col = 12:   Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True:      Gridsales.TextMatrix(2, 14) = "September":     Gridsales.TextMatrix(2, 15) = "September"
    Gridsales.Col = 14:    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True:    Gridsales.TextMatrix(2, 16) = "October":    Gridsales.TextMatrix(2, 17) = "October"
    Gridsales.Col = 16:     Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True: Gridsales.TextMatrix(2, 18) = "November": Gridsales.TextMatrix(2, 19) = "November"
    Gridsales.Col = 18:     Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True: Gridsales.TextMatrix(2, 20) = "December":   Gridsales.TextMatrix(2, 21) = "December"
    Gridsales.Col = 20:     Gridsales.Row = 2:     Gridsales.CellForeColor = vbBlack:     Gridsales.CellFontBold = True:    Gridsales.TextMatrix(2, 22) = "January":    Gridsales.TextMatrix(2, 23) = "January"
    Gridsales.Col = 22:     Gridsales.Row = 2:     Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True:    Gridsales.TextMatrix(2, 24) = "February":    Gridsales.TextMatrix(2, 25) = "February"
    Gridsales.Col = 24:    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True:   Gridsales.TextMatrix(2, 26) = "March": Gridsales.TextMatrix(2, 27) = "March"
    Gridsales.Col = 26:     Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True
    
    Gridsales.TextMatrix(3, 6) = "Qty":    Gridsales.TextMatrix(3, 7) = "Value": Gridsales.TextMatrix(3, 8) = "Qty":    Gridsales.TextMatrix(3, 9) = "Value"
    Gridsales.TextMatrix(3, 10) = "Qty":    Gridsales.TextMatrix(3, 11) = "Value":    Gridsales.TextMatrix(3, 12) = "Qty":    Gridsales.TextMatrix(3, 13) = "Value"
    Gridsales.TextMatrix(3, 14) = "Qty":    Gridsales.TextMatrix(3, 15) = "Value":    Gridsales.TextMatrix(3, 16) = "Qty":    Gridsales.TextMatrix(3, 17) = "Value"
    Gridsales.TextMatrix(3, 18) = "Qty":    Gridsales.TextMatrix(3, 19) = "Value":    Gridsales.TextMatrix(3, 20) = "Qty":    Gridsales.TextMatrix(3, 21) = "Value"
    Gridsales.TextMatrix(3, 22) = "Qty":    Gridsales.TextMatrix(3, 23) = "Value":    Gridsales.TextMatrix(3, 24) = "Qty":    Gridsales.TextMatrix(3, 25) = "Value"
    Gridsales.TextMatrix(3, 26) = "Qty":    Gridsales.TextMatrix(3, 27) = "Value"
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 2
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellBackColor = &HFFFFC0
    Next
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 3
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellBackColor = &HFFFFC0
    Next
    Gridsales.Rows = Gridsales.Rows + 1
    'GridSales.BorderStyle = flexBorderSingle
    Gridsales.Col = 0: Gridsales.Row = 3:    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10:    Gridsales.CellForeColor = vbBlack:    Gridsales.FixedRows = 2
    Gridsales.GridLinesFixed = flexGridNone:    Gridsales.Rows = 6
    For z = 1 To 27
        Gridsales.TextMatrix(4, z) = "EXPOERT & DOMESTIC"
    Next
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(4) = True
    For n = 1 To Gridsales.Cols - 1
        Gridsales.Row = 4
        Gridsales.Col = n
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellFontBold = True
        Gridsales.CellBackColor = vbGreen
        Gridsales.CellAlignment = flexAlignCenterTop
    Next
    Gridsales.Rows = 6
    i = 5
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.Col = 1
            Gridsales.Row = i
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &HC0C0C0
           For n = 2 To Gridsales.Cols - 1
                Gridsales.TextMatrix(i, n) = IIf(IsNull(mRs.Fields(n - 1)) = True, 0, mRs.Fields(n - 1))
                Gridsales.Col = n
                Gridsales.Row = i
                Gridsales.CellFontBold = True
                Gridsales.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
     mStr = " Select Code ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And  Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And  cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) And Code not in (Select code from itemmaster where grp  in ('100573')) group By Code"
    
    Gridsales.Rows = Gridsales.Rows + 5
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
        If mRs.Fields(0) = "SSPS" Then
            Gridsales.TextMatrix(i, 2) = Val(Gridsales.TextMatrix(i, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i, 3) = Val(Gridsales.TextMatrix(i, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i, 4) = Val(Gridsales.TextMatrix(i, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i, 5) = Val(Gridsales.TextMatrix(i, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i, 6) = Val(Gridsales.TextMatrix(i, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i, 7) = Val(Gridsales.TextMatrix(i, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i, 8) = Val(Gridsales.TextMatrix(i, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i, 9) = Val(Gridsales.TextMatrix(i, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i, 10) = Val(Gridsales.TextMatrix(i, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i, 11) = Val(Gridsales.TextMatrix(i, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i, 12) = Val(Gridsales.TextMatrix(i, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i, 13) = Val(Gridsales.TextMatrix(i, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i, 14) = Val(Gridsales.TextMatrix(i, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i, 15) = Val(Gridsales.TextMatrix(i, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i, 16) = Val(Gridsales.TextMatrix(i, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i, 17) = Val(Gridsales.TextMatrix(i, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i, 18) = Val(Gridsales.TextMatrix(i, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i, 19) = Val(Gridsales.TextMatrix(i, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i, 20) = Val(Gridsales.TextMatrix(i, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i, 21) = Val(Gridsales.TextMatrix(i, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i, 22) = Val(Gridsales.TextMatrix(i, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i, 23) = Val(Gridsales.TextMatrix(i, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i, 24) = Val(Gridsales.TextMatrix(i, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i, 25) = Val(Gridsales.TextMatrix(i, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i, 26) = Val(Gridsales.TextMatrix(i, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i, 27) = Val(Gridsales.TextMatrix(i, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
            Gridsales.TextMatrix(i + 1, 2) = Val(Gridsales.TextMatrix(i + 1, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 1, 3) = Val(Gridsales.TextMatrix(i + 1, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 1, 4) = Val(Gridsales.TextMatrix(i + 1, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 1, 5) = Val(Gridsales.TextMatrix(i + 1, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 1, 6) = Val(Gridsales.TextMatrix(i + 1, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 1, 7) = Val(Gridsales.TextMatrix(i + 1, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 1, 8) = Val(Gridsales.TextMatrix(i + 1, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 1, 9) = Val(Gridsales.TextMatrix(i + 1, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 1, 10) = Val(Gridsales.TextMatrix(i + 1, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 1, 11) = Val(Gridsales.TextMatrix(i + 1, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 1, 12) = Val(Gridsales.TextMatrix(i + 1, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 1, 13) = Val(Gridsales.TextMatrix(i + 1, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 1, 14) = Val(Gridsales.TextMatrix(i + 1, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 1, 15) = Val(Gridsales.TextMatrix(i + 1, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 1, 16) = Val(Gridsales.TextMatrix(i + 1, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 1, 17) = Val(Gridsales.TextMatrix(i + 1, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 1, 18) = Val(Gridsales.TextMatrix(i + 1, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 1, 19) = Val(Gridsales.TextMatrix(i + 1, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 1, 20) = Val(Gridsales.TextMatrix(i + 1, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 1, 21) = Val(Gridsales.TextMatrix(i + 1, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 1, 22) = Val(Gridsales.TextMatrix(i + 1, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 1, 23) = Val(Gridsales.TextMatrix(i + 1, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 1, 24) = Val(Gridsales.TextMatrix(i + 1, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 1, 25) = Val(Gridsales.TextMatrix(i + 1, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 1, 26) = Val(Gridsales.TextMatrix(i + 1, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 1, 27) = Val(Gridsales.TextMatrix(i + 1, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSBS" Then
            Gridsales.TextMatrix(i + 2, 2) = Val(Gridsales.TextMatrix(i + 2, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 2, 3) = Val(Gridsales.TextMatrix(i + 2, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 2, 4) = Val(Gridsales.TextMatrix(i + 2, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 2, 5) = Val(Gridsales.TextMatrix(i + 2, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 2, 6) = Val(Gridsales.TextMatrix(i + 2, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 2, 7) = Val(Gridsales.TextMatrix(i + 2, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 2, 8) = Val(Gridsales.TextMatrix(i + 2, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 2, 9) = Val(Gridsales.TextMatrix(i + 2, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 2, 10) = Val(Gridsales.TextMatrix(i + 2, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 2, 11) = Val(Gridsales.TextMatrix(i + 2, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 2, 12) = Val(Gridsales.TextMatrix(i + 2, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 2, 13) = Val(Gridsales.TextMatrix(i + 2, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 2, 14) = Val(Gridsales.TextMatrix(i + 2, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 2, 15) = Val(Gridsales.TextMatrix(i + 2, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 2, 16) = Val(Gridsales.TextMatrix(i + 2, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 2, 17) = Val(Gridsales.TextMatrix(i + 2, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 2, 18) = Val(Gridsales.TextMatrix(i + 2, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 2, 19) = Val(Gridsales.TextMatrix(i + 2, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 2, 20) = Val(Gridsales.TextMatrix(i + 2, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 2, 21) = Val(Gridsales.TextMatrix(i + 2, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 2, 22) = Val(Gridsales.TextMatrix(i + 2, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 2, 23) = Val(Gridsales.TextMatrix(i + 2, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 2, 24) = Val(Gridsales.TextMatrix(i + 2, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 2, 25) = Val(Gridsales.TextMatrix(i + 2, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 2, 26) = Val(Gridsales.TextMatrix(i + 2, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 2, 27) = Val(Gridsales.TextMatrix(i + 2, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSSET" Or mRs.Fields(0) = "SSEST" Then
            Gridsales.TextMatrix(i + 3, 2) = Val(Gridsales.TextMatrix(i + 3, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 3, 3) = Val(Gridsales.TextMatrix(i + 3, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 3, 4) = Val(Gridsales.TextMatrix(i + 3, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 3, 5) = Val(Gridsales.TextMatrix(i + 3, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 3, 6) = Val(Gridsales.TextMatrix(i + 3, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 3, 7) = Val(Gridsales.TextMatrix(i + 3, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 3, 8) = Val(Gridsales.TextMatrix(i + 3, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 3, 9) = Val(Gridsales.TextMatrix(i + 3, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 3, 10) = Val(Gridsales.TextMatrix(i + 3, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 3, 11) = Val(Gridsales.TextMatrix(i + 3, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 3, 12) = Val(Gridsales.TextMatrix(i + 3, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 3, 13) = Val(Gridsales.TextMatrix(i + 3, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 3, 14) = Val(Gridsales.TextMatrix(i + 3, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 3, 15) = Val(Gridsales.TextMatrix(i + 3, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 3, 16) = Val(Gridsales.TextMatrix(i + 3, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 3, 17) = Val(Gridsales.TextMatrix(i + 3, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 3, 18) = Val(Gridsales.TextMatrix(i + 3, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 3, 19) = Val(Gridsales.TextMatrix(i + 3, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 3, 20) = Val(Gridsales.TextMatrix(i + 3, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 3, 21) = Val(Gridsales.TextMatrix(i + 3, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 3, 22) = Val(Gridsales.TextMatrix(i + 3, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 3, 23) = Val(Gridsales.TextMatrix(i + 3, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 3, 24) = Val(Gridsales.TextMatrix(i + 3, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 3, 25) = Val(Gridsales.TextMatrix(i + 3, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 3, 26) = Val(Gridsales.TextMatrix(i + 3, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 3, 27) = Val(Gridsales.TextMatrix(i + 3, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSWET" Then
            Gridsales.TextMatrix(i + 4, 2) = Val(Gridsales.TextMatrix(i + 4, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 4, 3) = Val(Gridsales.TextMatrix(i + 4, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 4, 4) = Val(Gridsales.TextMatrix(i + 4, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 4, 5) = Val(Gridsales.TextMatrix(i + 4, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 4, 6) = Val(Gridsales.TextMatrix(i + 4, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 4, 7) = Val(Gridsales.TextMatrix(i + 4, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 4, 8) = Val(Gridsales.TextMatrix(i + 4, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 4, 9) = Val(Gridsales.TextMatrix(i + 4, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 4, 10) = Val(Gridsales.TextMatrix(i + 4, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 4, 11) = Val(Gridsales.TextMatrix(i + 4, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 4, 12) = Val(Gridsales.TextMatrix(i + 4, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 4, 13) = Val(Gridsales.TextMatrix(i + 4, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 4, 14) = Val(Gridsales.TextMatrix(i + 4, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 4, 15) = Val(Gridsales.TextMatrix(i + 4, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 4, 16) = Val(Gridsales.TextMatrix(i + 4, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 4, 17) = Val(Gridsales.TextMatrix(i + 4, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 4, 18) = Val(Gridsales.TextMatrix(i + 4, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 4, 19) = Val(Gridsales.TextMatrix(i + 4, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 4, 20) = Val(Gridsales.TextMatrix(i + 4, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 4, 21) = Val(Gridsales.TextMatrix(i + 4, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 4, 22) = Val(Gridsales.TextMatrix(i + 4, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 4, 23) = Val(Gridsales.TextMatrix(i + 4, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 4, 24) = Val(Gridsales.TextMatrix(i + 4, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 4, 25) = Val(Gridsales.TextMatrix(i + 4, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 4, 26) = Val(Gridsales.TextMatrix(i + 4, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 4, 27) = Val(Gridsales.TextMatrix(i + 4, 27)) + mRs.Fields(26)
        ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Then
            Gridsales.TextMatrix(i + 5, 2) = Val(Gridsales.TextMatrix(i + 5, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 5, 3) = Val(Gridsales.TextMatrix(i + 5, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 5, 4) = Val(Gridsales.TextMatrix(i + 5, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 5, 5) = Val(Gridsales.TextMatrix(i + 5, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 5, 6) = Val(Gridsales.TextMatrix(i + 5, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 5, 7) = Val(Gridsales.TextMatrix(i + 5, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 5, 8) = Val(Gridsales.TextMatrix(i + 5, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 5, 9) = Val(Gridsales.TextMatrix(i + 5, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 5, 10) = Val(Gridsales.TextMatrix(i + 5, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 5, 11) = Val(Gridsales.TextMatrix(i + 5, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 5, 12) = Val(Gridsales.TextMatrix(i + 5, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 5, 13) = Val(Gridsales.TextMatrix(i + 5, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 5, 14) = Val(Gridsales.TextMatrix(i + 5, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 5, 15) = Val(Gridsales.TextMatrix(i + 5, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 5, 16) = Val(Gridsales.TextMatrix(i + 5, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 5, 17) = Val(Gridsales.TextMatrix(i + 5, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 5, 18) = Val(Gridsales.TextMatrix(i + 5, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 5, 19) = Val(Gridsales.TextMatrix(i + 5, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 5, 20) = Val(Gridsales.TextMatrix(i + 5, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 5, 21) = Val(Gridsales.TextMatrix(i + 5, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 5, 22) = Val(Gridsales.TextMatrix(i + 5, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 5, 23) = Val(Gridsales.TextMatrix(i + 5, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 5, 24) = Val(Gridsales.TextMatrix(i + 5, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 5, 25) = Val(Gridsales.TextMatrix(i + 5, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 5, 26) = Val(Gridsales.TextMatrix(i + 5, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 5, 27) = Val(Gridsales.TextMatrix(i + 5, 27)) + mRs.Fields(26)
        End If
         ''SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST'
          mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
      Gridsales.TextMatrix(i, 1) = "SSPS"
           Gridsales.TextMatrix(i + 1, 1) = "SSTS & SSUS"
            Gridsales.TextMatrix(i + 2, 1) = "SSBS"
            Gridsales.TextMatrix(i + 3, 1) = "E.P.SEAMLESS"
            Gridsales.TextMatrix(i + 4, 1) = "E.P.WELDED"
            Gridsales.TextMatrix(i + 5, 1) = "WEDLED"
           
    'Flanges
    Gridsales.Rows = Gridsales.Rows + 1
    i = Gridsales.Rows - 1
    
    mOatype = ReadFile1(App.Path + "\TfatOaType.inf")
     mStr = " Select 'Flanges' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And  Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And  cancflag = 0  And Subtype = 'OS'    And Type in (" + mOatype + ") And Code like 'SSFC%'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Gridsales.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Gridsales.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Gridsales.TextMatrix(i, 8) = IIf(IsNull(mRs.Fields(7)) = True, 0, mRs.Fields(7))
            Gridsales.TextMatrix(i, 9) = IIf(IsNull(mRs.Fields(8)) = True, 0, mRs.Fields(8))
            Gridsales.TextMatrix(i, 10) = IIf(IsNull(mRs.Fields(9)) = True, 0, mRs.Fields(9))
            Gridsales.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, 0, mRs.Fields(10))
            Gridsales.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, 0, mRs.Fields(11))
            Gridsales.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, 0, mRs.Fields(12))
            Gridsales.TextMatrix(i, 14) = IIf(IsNull(mRs.Fields(13)) = True, 0, mRs.Fields(13))
            Gridsales.TextMatrix(i, 15) = IIf(IsNull(mRs.Fields(14)) = True, 0, mRs.Fields(14))
            Gridsales.TextMatrix(i, 16) = IIf(IsNull(mRs.Fields(15)) = True, 0, mRs.Fields(15))
            Gridsales.TextMatrix(i, 17) = IIf(IsNull(mRs.Fields(16)) = True, 0, mRs.Fields(16))
            Gridsales.TextMatrix(i, 18) = IIf(IsNull(mRs.Fields(17)) = True, 0, mRs.Fields(17))
            Gridsales.TextMatrix(i, 19) = IIf(IsNull(mRs.Fields(18)) = True, 0, mRs.Fields(18))
            Gridsales.TextMatrix(i, 20) = IIf(IsNull(mRs.Fields(19)) = True, 0, mRs.Fields(19))
            Gridsales.TextMatrix(i, 21) = IIf(IsNull(mRs.Fields(20)) = True, 0, mRs.Fields(20))
            Gridsales.TextMatrix(i, 22) = IIf(IsNull(mRs.Fields(21)) = True, 0, mRs.Fields(21))
            Gridsales.TextMatrix(i, 23) = IIf(IsNull(mRs.Fields(22)) = True, 0, mRs.Fields(22))
            Gridsales.TextMatrix(i, 24) = IIf(IsNull(mRs.Fields(23)) = True, 0, mRs.Fields(23))
            Gridsales.TextMatrix(i, 25) = IIf(IsNull(mRs.Fields(24)) = True, 0, mRs.Fields(24))
            Gridsales.TextMatrix(i, 26) = IIf(IsNull(mRs.Fields(25)) = True, 0, mRs.Fields(25))
            Gridsales.TextMatrix(i, 27) = IIf(IsNull(mRs.Fields(26)) = True, 0, mRs.Fields(26))
          '  i = i + 1
          '  Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    Else
          Gridsales.TextMatrix(i, 1) = "Flanges"
    End If
    mRs.Close
    
    Gridsales.Rows = Gridsales.Rows + 1
    i = i + 1
    'Fittings
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittings.inf")
     mStr = " Select 'Fittings' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And  Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And  cancflag = 0  And Subtype = 'OS'    And Type in (" + mOatype + ") And Code in (Select code from itemmaster where grp in  ('100573'))"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Gridsales.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Gridsales.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Gridsales.TextMatrix(i, 8) = IIf(IsNull(mRs.Fields(7)) = True, 0, mRs.Fields(7))
            Gridsales.TextMatrix(i, 9) = IIf(IsNull(mRs.Fields(8)) = True, 0, mRs.Fields(8))
            Gridsales.TextMatrix(i, 10) = IIf(IsNull(mRs.Fields(9)) = True, 0, mRs.Fields(9))
            Gridsales.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, 0, mRs.Fields(10))
            Gridsales.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, 0, mRs.Fields(11))
            Gridsales.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, 0, mRs.Fields(12))
            Gridsales.TextMatrix(i, 14) = IIf(IsNull(mRs.Fields(13)) = True, 0, mRs.Fields(13))
            Gridsales.TextMatrix(i, 15) = IIf(IsNull(mRs.Fields(14)) = True, 0, mRs.Fields(14))
            Gridsales.TextMatrix(i, 16) = IIf(IsNull(mRs.Fields(15)) = True, 0, mRs.Fields(15))
            Gridsales.TextMatrix(i, 17) = IIf(IsNull(mRs.Fields(16)) = True, 0, mRs.Fields(16))
            Gridsales.TextMatrix(i, 18) = IIf(IsNull(mRs.Fields(17)) = True, 0, mRs.Fields(17))
            Gridsales.TextMatrix(i, 19) = IIf(IsNull(mRs.Fields(18)) = True, 0, mRs.Fields(18))
            Gridsales.TextMatrix(i, 20) = IIf(IsNull(mRs.Fields(19)) = True, 0, mRs.Fields(19))
            Gridsales.TextMatrix(i, 21) = IIf(IsNull(mRs.Fields(20)) = True, 0, mRs.Fields(20))
            Gridsales.TextMatrix(i, 22) = IIf(IsNull(mRs.Fields(21)) = True, 0, mRs.Fields(21))
            Gridsales.TextMatrix(i, 23) = IIf(IsNull(mRs.Fields(22)) = True, 0, mRs.Fields(22))
            Gridsales.TextMatrix(i, 24) = IIf(IsNull(mRs.Fields(23)) = True, 0, mRs.Fields(23))
            Gridsales.TextMatrix(i, 25) = IIf(IsNull(mRs.Fields(24)) = True, 0, mRs.Fields(24))
            Gridsales.TextMatrix(i, 26) = IIf(IsNull(mRs.Fields(25)) = True, 0, mRs.Fields(25))
            Gridsales.TextMatrix(i, 27) = IIf(IsNull(mRs.Fields(26)) = True, 0, mRs.Fields(26))
            'i = i + 1
           ' Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    Else
          Gridsales.TextMatrix(i, 1) = "Fittings"
    End If
    mRs.Close
   ' GridSales.Rows = GridSales.Rows - 1
    For i = 1 To Gridsales.Rows - 1
        For n = 1 To Gridsales.Cols - 1
            Gridsales.ColWidth(n) = 1300
            If i > 5 Then
            Gridsales.Row = i
            Gridsales.Col = n
            Gridsales.CellBackColor = vbWhite
            End If
        Next
    Next
    Gridsales.Height = Gridsales.Rows * 450
    Dim Y As Integer
    Gridsales.ColWidth(0) = 0
    'GridSales.Rows = GridSales.Rows - 1
    Gridsales.Left = CmdOABook.Width + 500
    
    GetMonthlyBooking
    
     Gridsales.Width = FrmDashBoard.Width - (CmdOABook.Width + 800)
    GridOAProd.Width = Gridsales.Width
    Gridsales.ScrollBars = flexScrollBarBoth
    GridOAProd.ScrollBars = flexScrollBarBoth
    GridOAProd.Height = FrmDashBoard.Height - (Gridsales.Height + 500)
    GridOAProd.Top = Gridsales.Height
    Gridsales.Top = Gridsales.Top - 400
    
End Sub
Private Function GetMonthlyBooking()
    Dim mRs As New ADODB.Recordset, mOatype As String
    Dim mYearCode As String
    GridOA.Left = CmdOABook.Width + Gridsales.Width + 500
    Gridsales.Width = frmmain.Width - CmdOABook.Width
    Gridsales.ScrollBars = flexScrollBarBoth
    GridOA.Visible = False
    GridOAProd.Visible = True
    GridOAProd.Top = Gridsales.Height
    GridOAProd.Left = Gridsales.Left
    GridOAProd.Rows = 4
    GridOAProd.Cols = 28
    GridOAProd.Width = Gridsales.Width
    
    mYearCode = GetYearCodeOld(Now)
    'mYearCode = mYearCode - 1
    'mYearCode = "00" + CStr(mYearCode)
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
     mStr = " Select 'Total' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And  YearCode= '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And  YearCode= '" + mYearCode + "' Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And  YearCode= '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And  YearCode= '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And  YearCode= '" + mYearCode + "' Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot, Round(Sum(Case When Month(Docdate) = 2 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And  YearCode= '" + mYearCode + "' Then Abs(Qty*rate) Else 0 End),0) as Maramt  " _
    & " from Ordersstk  Where  Branch = 'HO' And  YearCode= '" + mYearCode + "' And  cancflag = 0  And Subtype = 'OS'  And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.Cols = 28:    GridOAProd.Rows = 4:    GridOAProd.FixedRows = 3:    GridOAProd.Col = 0:    GridOAProd.Row = 0
    GridOAProd.CellFontBold = True:    GridOAProd.CellFontSize = 11:    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontName = "Tahoma":    GridOAProd.CellFontUnderline = True:    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450:    GridOAProd.GridLinesFixed = flexGridDots:    GridOAProd.Width = frmmain.Width - 600
    For i = 1 To 3
        GridOAProd.Col = i
        GridOAProd.Row = 1
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 9
    Next
    For z = 1 To 27
        GridOAProd.TextMatrix(1, z) = "Previous Year"
    Next
    GridOAProd.Col = 2:      GridOAProd.Row = 1:     GridOAProd.CellForeColor = vbBlack:     GridOAProd.CellFontBold = True
    GridOAProd.MergeCells = flexMergeFree:    GridOAProd.MergeRow(1) = True
    GridOAProd.TextMatrix(2, 2) = "Total": GridOAProd.TextMatrix(2, 3) = "Total"
    GridOAProd.Col = 2:    GridOAProd.Row = 2:    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True:    GridOAProd.MergeCells = flexMergeFree:    GridOAProd.MergeRow(2) = True
    GridOAProd.TextMatrix(3, 2) = "Qty":    GridOAProd.TextMatrix(3, 3) = "Value":    GridOAProd.TextMatrix(2, 4) = "April"
    GridOAProd.TextMatrix(2, 5) = "April":    GridOAProd.Col = 4:    GridOAProd.Row = 2:    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True:    GridOAProd.MergeCells = flexMergeFree:    GridOAProd.MergeRow(2) = True
    GridOAProd.TextMatrix(3, 4) = "Qty":    GridOAProd.TextMatrix(3, 5) = "Value"
    GridOAProd.TextMatrix(2, 6) = "May":    GridOAProd.TextMatrix(2, 7) = "May"
    GridOAProd.Col = 6:    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack:    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 8) = "June":    GridOAProd.TextMatrix(2, 9) = "June"
    GridOAProd.Col = 8:    GridOAProd.Row = 2:    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True:    GridOAProd.TextMatrix(2, 10) = "July":    GridOAProd.TextMatrix(2, 11) = "July"
    GridOAProd.Col = 10:    GridOAProd.Row = 2:
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 12) = "August"
    GridOAProd.TextMatrix(2, 13) = "August"
    GridOAProd.Col = 12
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 14) = "September"
    GridOAProd.TextMatrix(2, 15) = "September"
    GridOAProd.Col = 14
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 16) = "October"
    GridOAProd.TextMatrix(2, 17) = "October"
    GridOAProd.Col = 16
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 18) = "November"
    GridOAProd.TextMatrix(2, 19) = "November"
    GridOAProd.Col = 18
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 20) = "December"
    GridOAProd.TextMatrix(2, 21) = "December"
    GridOAProd.Col = 20
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 22) = "January"
    GridOAProd.TextMatrix(2, 23) = "January"
    GridOAProd.Col = 22
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 24) = "February"
    GridOAProd.TextMatrix(2, 25) = "February"
    GridOAProd.Col = 24
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 26) = "March"
    GridOAProd.TextMatrix(2, 27) = "March"
    GridOAProd.Col = 26
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(3, 6) = "Qty"
    GridOAProd.TextMatrix(3, 7) = "Value"
    GridOAProd.TextMatrix(3, 8) = "Qty"
    GridOAProd.TextMatrix(3, 9) = "Value"
    GridOAProd.TextMatrix(3, 10) = "Qty"
    GridOAProd.TextMatrix(3, 11) = "Value"
    GridOAProd.TextMatrix(3, 12) = "Qty"
    GridOAProd.TextMatrix(3, 13) = "Value"
    GridOAProd.TextMatrix(3, 14) = "Qty"
    GridOAProd.TextMatrix(3, 15) = "Value"
    GridOAProd.TextMatrix(3, 16) = "Qty"
    GridOAProd.TextMatrix(3, 17) = "Value"
    GridOAProd.TextMatrix(3, 18) = "Qty"
    GridOAProd.TextMatrix(3, 19) = "Value"
    GridOAProd.TextMatrix(3, 20) = "Qty"
    GridOAProd.TextMatrix(3, 21) = "Value"
    GridOAProd.TextMatrix(3, 22) = "Qty"
    GridOAProd.TextMatrix(3, 23) = "Value"
    GridOAProd.TextMatrix(3, 24) = "Qty"
    GridOAProd.TextMatrix(3, 25) = "Value"
    GridOAProd.TextMatrix(3, 26) = "Qty"
    GridOAProd.TextMatrix(3, 27) = "Value"
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 2
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 8
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellBackColor = &HFFFFC0
    Next
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 3
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 8
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellBackColor = &HFFFFC0
    Next
    GridOAProd.Rows = GridOAProd.Rows + 1
    GridOAProd.Col = 0
    GridOAProd.Row = 3
    GridOAProd.CellFontBold = True
    GridOAProd.CellFontSize = 10
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.FixedRows = 2
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Rows = 6
    For z = 1 To 27
        GridOAProd.TextMatrix(4, z) = "EXPOERT & DOMESTIC"
    Next
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(4) = True
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.Row = 4
        GridOAProd.Col = n
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellFontBold = True
        GridOAProd.CellBackColor = vbGreen
        GridOAProd.CellAlignment = flexAlignCenterTop
    Next
    GridOAProd.Rows = 6
    i = 5
   If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = "Total"
            GridOAProd.Col = 1
            GridOAProd.Row = i
            GridOAProd.CellFontBold = True
            GridOAProd.CellBackColor = &HC0C0C0
            For n = 2 To GridOAProd.Cols - 1
                GridOAProd.TextMatrix(i, n) = mRs.Fields(n - 1)
                GridOAProd.Col = n
                GridOAProd.Row = i
                GridOAProd.CellFontBold = True
                GridOAProd.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    mOatype = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = " Select Code ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
    & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
    & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And YearCode= '" + mYearCode + "' And  cancflag = 0 And  Subtype = 'OS'      And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST','SSWET','SSSET','SSWT','SSPW','SSUW') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) And code not in (select code from itemmaster where grp  in ('100573')) group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.Rows = GridOAProd.Rows + 5
         
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
        If mRs.Fields(0) = "SSPS" Then
            GridOAProd.TextMatrix(i, 1) = "SSPS"
            GridOAProd.TextMatrix(i, 2) = Val(GridOAProd.TextMatrix(i, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i, 3) = Val(GridOAProd.TextMatrix(i, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i, 4) = Val(GridOAProd.TextMatrix(i, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i, 5) = Val(GridOAProd.TextMatrix(i, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i, 6) = Val(GridOAProd.TextMatrix(i, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i, 7) = Val(GridOAProd.TextMatrix(i, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i, 8) = Val(GridOAProd.TextMatrix(i, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i, 9) = Val(GridOAProd.TextMatrix(i, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i, 10) = Val(GridOAProd.TextMatrix(i, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i, 11) = Val(GridOAProd.TextMatrix(i, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i, 12) = Val(GridOAProd.TextMatrix(i, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i, 13) = Val(GridOAProd.TextMatrix(i, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i, 14) = Val(GridOAProd.TextMatrix(i, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i, 15) = Val(GridOAProd.TextMatrix(i, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i, 16) = Val(GridOAProd.TextMatrix(i, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i, 17) = Val(GridOAProd.TextMatrix(i, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i, 18) = Val(GridOAProd.TextMatrix(i, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i, 19) = Val(GridOAProd.TextMatrix(i, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i, 20) = Val(GridOAProd.TextMatrix(i, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i, 21) = Val(GridOAProd.TextMatrix(i, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i, 22) = Val(GridOAProd.TextMatrix(i, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i, 23) = Val(GridOAProd.TextMatrix(i, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i, 24) = Val(GridOAProd.TextMatrix(i, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i, 25) = Val(GridOAProd.TextMatrix(i, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i, 26) = Val(GridOAProd.TextMatrix(i, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i, 27) = Val(GridOAProd.TextMatrix(i, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
            GridOAProd.TextMatrix(i + 1, 1) = "SSTS & SSUS"
            GridOAProd.TextMatrix(i + 1, 2) = Val(GridOAProd.TextMatrix(i + 1, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 1, 3) = Val(GridOAProd.TextMatrix(i + 1, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 1, 4) = Val(GridOAProd.TextMatrix(i + 1, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 1, 5) = Val(GridOAProd.TextMatrix(i + 1, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 1, 6) = Val(GridOAProd.TextMatrix(i + 1, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 1, 7) = Val(GridOAProd.TextMatrix(i + 1, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 1, 8) = Val(GridOAProd.TextMatrix(i + 1, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 1, 9) = Val(GridOAProd.TextMatrix(i + 1, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 1, 10) = Val(GridOAProd.TextMatrix(i + 1, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 1, 11) = Val(GridOAProd.TextMatrix(i + 1, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 1, 12) = Val(GridOAProd.TextMatrix(i + 1, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 1, 13) = Val(GridOAProd.TextMatrix(i + 1, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 1, 14) = Val(GridOAProd.TextMatrix(i + 1, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 1, 15) = Val(GridOAProd.TextMatrix(i + 1, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 1, 16) = Val(GridOAProd.TextMatrix(i + 1, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 1, 17) = Val(GridOAProd.TextMatrix(i + 1, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 1, 18) = Val(GridOAProd.TextMatrix(i + 1, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 1, 19) = Val(GridOAProd.TextMatrix(i + 1, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 1, 20) = Val(GridOAProd.TextMatrix(i + 1, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 1, 21) = Val(GridOAProd.TextMatrix(i + 1, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 1, 22) = Val(GridOAProd.TextMatrix(i + 1, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 1, 23) = Val(GridOAProd.TextMatrix(i + 1, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 1, 24) = Val(GridOAProd.TextMatrix(i + 1, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 1, 25) = Val(GridOAProd.TextMatrix(i + 1, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 1, 26) = Val(GridOAProd.TextMatrix(i + 1, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 1, 27) = Val(GridOAProd.TextMatrix(i + 1, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSBS" Then
            GridOAProd.TextMatrix(i + 2, 1) = "SSBS"
            GridOAProd.TextMatrix(i + 2, 2) = Val(GridOAProd.TextMatrix(i + 2, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 2, 3) = Val(GridOAProd.TextMatrix(i + 2, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 2, 4) = Val(GridOAProd.TextMatrix(i + 2, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 2, 5) = Val(GridOAProd.TextMatrix(i + 2, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 2, 6) = Val(GridOAProd.TextMatrix(i + 2, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 2, 7) = Val(GridOAProd.TextMatrix(i + 2, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 2, 8) = Val(GridOAProd.TextMatrix(i + 2, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 2, 9) = Val(GridOAProd.TextMatrix(i + 2, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 2, 10) = Val(GridOAProd.TextMatrix(i + 2, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 2, 11) = Val(GridOAProd.TextMatrix(i + 2, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 2, 12) = Val(GridOAProd.TextMatrix(i + 2, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 2, 13) = Val(GridOAProd.TextMatrix(i + 2, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 2, 14) = Val(GridOAProd.TextMatrix(i + 2, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 2, 15) = Val(GridOAProd.TextMatrix(i + 2, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 2, 16) = Val(GridOAProd.TextMatrix(i + 2, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 2, 17) = Val(GridOAProd.TextMatrix(i + 2, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 2, 18) = Val(GridOAProd.TextMatrix(i + 2, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 2, 19) = Val(GridOAProd.TextMatrix(i + 2, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 2, 20) = Val(GridOAProd.TextMatrix(i + 2, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 2, 21) = Val(GridOAProd.TextMatrix(i + 2, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 2, 22) = Val(GridOAProd.TextMatrix(i + 2, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 2, 23) = Val(GridOAProd.TextMatrix(i + 2, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 2, 24) = Val(GridOAProd.TextMatrix(i + 2, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 2, 25) = Val(GridOAProd.TextMatrix(i + 2, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 2, 26) = Val(GridOAProd.TextMatrix(i + 2, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 2, 27) = Val(GridOAProd.TextMatrix(i + 2, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSSET" Or mRs.Fields(0) = "SSEST" Then
            GridOAProd.TextMatrix(i + 3, 1) = "E.P.SEAMLESS"
            GridOAProd.TextMatrix(i + 3, 2) = Val(GridOAProd.TextMatrix(i + 3, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 3, 3) = Val(GridOAProd.TextMatrix(i + 3, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 3, 4) = Val(GridOAProd.TextMatrix(i + 3, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 3, 5) = Val(GridOAProd.TextMatrix(i + 3, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 3, 6) = Val(GridOAProd.TextMatrix(i + 3, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 3, 7) = Val(GridOAProd.TextMatrix(i + 3, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 3, 8) = Val(GridOAProd.TextMatrix(i + 3, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 3, 9) = Val(GridOAProd.TextMatrix(i + 3, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 3, 10) = Val(GridOAProd.TextMatrix(i + 3, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 3, 11) = Val(GridOAProd.TextMatrix(i + 3, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 3, 12) = Val(GridOAProd.TextMatrix(i + 3, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 3, 13) = Val(GridOAProd.TextMatrix(i + 3, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 3, 14) = Val(GridOAProd.TextMatrix(i + 3, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 3, 15) = Val(GridOAProd.TextMatrix(i + 3, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 3, 16) = Val(GridOAProd.TextMatrix(i + 3, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 3, 17) = Val(GridOAProd.TextMatrix(i + 3, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 3, 18) = Val(GridOAProd.TextMatrix(i + 3, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 3, 19) = Val(GridOAProd.TextMatrix(i + 3, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 3, 20) = Val(GridOAProd.TextMatrix(i + 3, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 3, 21) = Val(GridOAProd.TextMatrix(i + 3, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 3, 22) = Val(GridOAProd.TextMatrix(i + 3, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 3, 23) = Val(GridOAProd.TextMatrix(i + 3, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 3, 24) = Val(GridOAProd.TextMatrix(i + 3, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 3, 25) = Val(GridOAProd.TextMatrix(i + 3, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 3, 26) = Val(GridOAProd.TextMatrix(i + 3, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 3, 27) = Val(GridOAProd.TextMatrix(i + 3, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSWET" Then
            GridOAProd.TextMatrix(i + 4, 1) = "E.P.WELDED"
            GridOAProd.TextMatrix(i + 4, 2) = Val(GridOAProd.TextMatrix(i + 4, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 4, 3) = Val(GridOAProd.TextMatrix(i + 4, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 4, 4) = Val(GridOAProd.TextMatrix(i + 4, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 4, 5) = Val(GridOAProd.TextMatrix(i + 4, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 4, 6) = Val(GridOAProd.TextMatrix(i + 4, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 4, 7) = Val(GridOAProd.TextMatrix(i + 4, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 4, 8) = Val(GridOAProd.TextMatrix(i + 4, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 4, 9) = Val(GridOAProd.TextMatrix(i + 4, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 4, 10) = Val(GridOAProd.TextMatrix(i + 4, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 4, 11) = Val(GridOAProd.TextMatrix(i + 4, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 4, 12) = Val(GridOAProd.TextMatrix(i + 4, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 4, 13) = Val(GridOAProd.TextMatrix(i + 4, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 4, 14) = Val(GridOAProd.TextMatrix(i + 4, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 4, 15) = Val(GridOAProd.TextMatrix(i + 4, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 4, 16) = Val(GridOAProd.TextMatrix(i + 4, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 4, 17) = Val(GridOAProd.TextMatrix(i + 4, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 4, 18) = Val(GridOAProd.TextMatrix(i + 4, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 4, 19) = Val(GridOAProd.TextMatrix(i + 4, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 4, 20) = Val(GridOAProd.TextMatrix(i + 4, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 4, 21) = Val(GridOAProd.TextMatrix(i + 4, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 4, 22) = Val(GridOAProd.TextMatrix(i + 4, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 4, 23) = Val(GridOAProd.TextMatrix(i + 4, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 4, 24) = Val(GridOAProd.TextMatrix(i + 4, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 4, 25) = Val(GridOAProd.TextMatrix(i + 4, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 4, 26) = Val(GridOAProd.TextMatrix(i + 4, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 4, 27) = Val(GridOAProd.TextMatrix(i + 4, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Then
            GridOAProd.TextMatrix(i + 5, 1) = "WELDED"
            GridOAProd.TextMatrix(i + 5, 2) = Val(GridOAProd.TextMatrix(i + 5, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 5, 3) = Val(GridOAProd.TextMatrix(i + 5, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 5, 4) = Val(GridOAProd.TextMatrix(i + 5, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 5, 5) = Val(GridOAProd.TextMatrix(i + 5, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 5, 6) = Val(GridOAProd.TextMatrix(i + 5, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 5, 7) = Val(GridOAProd.TextMatrix(i + 5, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 5, 8) = Val(GridOAProd.TextMatrix(i + 5, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 5, 9) = Val(GridOAProd.TextMatrix(i + 5, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 5, 10) = Val(GridOAProd.TextMatrix(i + 5, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 5, 11) = Val(GridOAProd.TextMatrix(i + 5, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 5, 12) = Val(GridOAProd.TextMatrix(i + 5, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 5, 13) = Val(GridOAProd.TextMatrix(i + 5, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 5, 14) = Val(GridOAProd.TextMatrix(i + 5, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 5, 15) = Val(GridOAProd.TextMatrix(i + 5, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 5, 16) = Val(GridOAProd.TextMatrix(i + 5, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 5, 17) = Val(GridOAProd.TextMatrix(i + 5, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 5, 18) = Val(GridOAProd.TextMatrix(i + 5, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 5, 19) = Val(GridOAProd.TextMatrix(i + 5, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 5, 20) = Val(GridOAProd.TextMatrix(i + 5, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 5, 21) = Val(GridOAProd.TextMatrix(i + 5, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 5, 22) = Val(GridOAProd.TextMatrix(i + 5, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 5, 23) = Val(GridOAProd.TextMatrix(i + 5, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 5, 24) = Val(GridOAProd.TextMatrix(i + 5, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 5, 25) = Val(GridOAProd.TextMatrix(i + 5, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 5, 26) = Val(GridOAProd.TextMatrix(i + 5, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 5, 27) = Val(GridOAProd.TextMatrix(i + 5, 27)) + mRs.Fields(26)
         End If
         ''SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar'
            mRs.MoveNext
        Loop
    End If
    mRs.Close
     GridOAProd.TextMatrix(i, 1) = "SSPS"
           GridOAProd.TextMatrix(i + 1, 1) = "SSTS & SSUS"
            GridOAProd.TextMatrix(i + 2, 1) = "SSBS"
            GridOAProd.TextMatrix(i + 3, 1) = "E.P.SEAMLESS"
            GridOAProd.TextMatrix(i + 4, 1) = "E.P.WELDED"
            GridOAProd.TextMatrix(i + 5, 1) = "WEDLED"
           
    
    GridOAProd.Rows = GridOAProd.Rows + 1
    i = GridOAProd.Rows - 1
    'Flanges previous year
    mOatype = ReadFile1(App.Path + "\TfatOaType.inf")
    mStr = " Select 'Flanges' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
        & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
        & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
        & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
        & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
        & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as JulyTot," _
        & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
        & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
        & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
        & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as SepTot," _
        & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
        & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
        & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
        & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
        & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
        & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
        & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
        & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
        & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
        & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot," _
        & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
        & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And YearCode= '" + mYearCode + "' And  cancflag = 0 And  Subtype = 'OS'  And Type in (" + mOatype + ") And code like 'SSFC%' "
        
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = mRs.Fields(0)
            GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridOAProd.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridOAProd.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridOAProd.TextMatrix(i, 8) = IIf(IsNull(mRs.Fields(7)) = True, 0, mRs.Fields(7))
            GridOAProd.TextMatrix(i, 9) = IIf(IsNull(mRs.Fields(8)) = True, 0, mRs.Fields(8))
            GridOAProd.TextMatrix(i, 10) = IIf(IsNull(mRs.Fields(9)) = True, 0, mRs.Fields(9))
            GridOAProd.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, 0, mRs.Fields(10))
            GridOAProd.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, 0, mRs.Fields(11))
            GridOAProd.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, 0, mRs.Fields(12))
            GridOAProd.TextMatrix(i, 14) = IIf(IsNull(mRs.Fields(13)) = True, 0, mRs.Fields(13))
            GridOAProd.TextMatrix(i, 15) = IIf(IsNull(mRs.Fields(14)) = True, 0, mRs.Fields(14))
            GridOAProd.TextMatrix(i, 16) = IIf(IsNull(mRs.Fields(15)) = True, 0, mRs.Fields(15))
            GridOAProd.TextMatrix(i, 17) = IIf(IsNull(mRs.Fields(16)) = True, 0, mRs.Fields(16))
            GridOAProd.TextMatrix(i, 18) = IIf(IsNull(mRs.Fields(17)) = True, 0, mRs.Fields(17))
            GridOAProd.TextMatrix(i, 19) = IIf(IsNull(mRs.Fields(18)) = True, 0, mRs.Fields(18))
            GridOAProd.TextMatrix(i, 20) = IIf(IsNull(mRs.Fields(19)) = True, 0, mRs.Fields(19))
            GridOAProd.TextMatrix(i, 21) = IIf(IsNull(mRs.Fields(20)) = True, 0, mRs.Fields(20))
            GridOAProd.TextMatrix(i, 22) = IIf(IsNull(mRs.Fields(21)) = True, 0, mRs.Fields(21))
            GridOAProd.TextMatrix(i, 23) = IIf(IsNull(mRs.Fields(22)) = True, 0, mRs.Fields(22))
            GridOAProd.TextMatrix(i, 24) = IIf(IsNull(mRs.Fields(23)) = True, 0, mRs.Fields(23))
            GridOAProd.TextMatrix(i, 25) = IIf(IsNull(mRs.Fields(24)) = True, 0, mRs.Fields(24))
            GridOAProd.TextMatrix(i, 26) = IIf(IsNull(mRs.Fields(25)) = True, 0, mRs.Fields(25))
            GridOAProd.TextMatrix(i, 27) = IIf(IsNull(mRs.Fields(26)) = True, 0, mRs.Fields(26))
           ' i = i + 1
           ' GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
    Else
            GridOAProd.TextMatrix(i, 1) = "Flanges"
    End If
    mRs.Close
    
    

    GridOAProd.Rows = GridOAProd.Rows + 1
    i = GridOAProd.Rows - 1
    'Fittings previous year
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittings.inf")
    mStr = " Select 'Fittings' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
        & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
        & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
        & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
        & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
        & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as JulyTot," _
        & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
        & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
        & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
        & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as SepTot," _
        & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
        & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
        & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
        & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
        & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
        & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
        & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
        & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
        & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
        & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot," _
        & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
        & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And YearCode= '" + mYearCode + "' And  cancflag = 0 And  Subtype = 'OS'  And Type in (" + mOatype + ") And code in (select code from itemmaster where grp in  ('100573')) "
        
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = mRs.Fields(0)
            GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridOAProd.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridOAProd.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridOAProd.TextMatrix(i, 8) = IIf(IsNull(mRs.Fields(7)) = True, 0, mRs.Fields(7))
            GridOAProd.TextMatrix(i, 9) = IIf(IsNull(mRs.Fields(8)) = True, 0, mRs.Fields(8))
            GridOAProd.TextMatrix(i, 10) = IIf(IsNull(mRs.Fields(9)) = True, 0, mRs.Fields(9))
            GridOAProd.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, 0, mRs.Fields(10))
            GridOAProd.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, 0, mRs.Fields(11))
            GridOAProd.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, 0, mRs.Fields(12))
            GridOAProd.TextMatrix(i, 14) = IIf(IsNull(mRs.Fields(13)) = True, 0, mRs.Fields(13))
            GridOAProd.TextMatrix(i, 15) = IIf(IsNull(mRs.Fields(14)) = True, 0, mRs.Fields(14))
            GridOAProd.TextMatrix(i, 16) = IIf(IsNull(mRs.Fields(15)) = True, 0, mRs.Fields(15))
            GridOAProd.TextMatrix(i, 17) = IIf(IsNull(mRs.Fields(16)) = True, 0, mRs.Fields(16))
            GridOAProd.TextMatrix(i, 18) = IIf(IsNull(mRs.Fields(17)) = True, 0, mRs.Fields(17))
            GridOAProd.TextMatrix(i, 19) = IIf(IsNull(mRs.Fields(18)) = True, 0, mRs.Fields(18))
            GridOAProd.TextMatrix(i, 20) = IIf(IsNull(mRs.Fields(19)) = True, 0, mRs.Fields(19))
            GridOAProd.TextMatrix(i, 21) = IIf(IsNull(mRs.Fields(20)) = True, 0, mRs.Fields(20))
            GridOAProd.TextMatrix(i, 22) = IIf(IsNull(mRs.Fields(21)) = True, 0, mRs.Fields(21))
            GridOAProd.TextMatrix(i, 23) = IIf(IsNull(mRs.Fields(22)) = True, 0, mRs.Fields(22))
            GridOAProd.TextMatrix(i, 24) = IIf(IsNull(mRs.Fields(23)) = True, 0, mRs.Fields(23))
            GridOAProd.TextMatrix(i, 25) = IIf(IsNull(mRs.Fields(24)) = True, 0, mRs.Fields(24))
            GridOAProd.TextMatrix(i, 26) = IIf(IsNull(mRs.Fields(25)) = True, 0, mRs.Fields(25))
            GridOAProd.TextMatrix(i, 27) = IIf(IsNull(mRs.Fields(26)) = True, 0, mRs.Fields(26))
            'i = i + 1
            'GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
    Else
    GridOAProd.TextMatrix(i, 1) = "Fittings"
    End If
    mRs.Close
    
    For i = 1 To GridOAProd.Rows - 1
        For n = 1 To GridOAProd.Cols - 1
            GridOAProd.ColWidth(n) = 1300
            If i > 5 Then
            GridOAProd.Row = i
            GridOAProd.Col = n
            GridOAProd.CellBackColor = vbWhite
            End If
        Next
    Next
    GridOAProd.Left = Gridsales.Left:    GridOAProd.ColWidth(0) = 0:    Gridsales.ScrollBars = flexScrollBarBoth:    GridOAProd.Visible = True:    Gridsales.Visible = True:    GridOAProd.Top = Gridsales.Top + Gridsales.Height + 500
    GridOAProd.Height = GridOAProd.Rows * 500: GridOAProd.Width = Gridsales.Width
    GridOAProd.Top = Gridsales.Height
    GridOAProd.Rows = Gridsales.Rows: GridOAProd.ScrollBars = flexScrollBarBoth: GridOAProd.Height = Gridsales.Height
  '  GridOAProd.Rows = GridOAProd.Rows - 1
  '  Gridsales.Rows = Gridsales.Rows - 1
    Gridsales.Height = GridOAProd.Height
    Gridsales.Width = Gridsales.Width - 1000
    GridOAProd.Width = Gridsales.Width
    GridOAProd.FixedCols = 4
    Gridsales.FixedCols = 4
    GridOAProd.GridLinesFixed = flexGridInset
    Gridsales.GridLinesFixed = flexGridInset
    
    GridOAProd.FixedRows = 2
    Gridsales.FixedRows = 2
    Gridsales.BorderStyle = flexBorderSingle
    GridOAProd.BorderStyle = flexBorderSingle
        For z = 4 To Gridsales.Cols - 1
        Gridsales.TextMatrix(1, z) = " "
    Next
    Gridsales.MergeRow(4) = True
    For z = 4 To GridOAProd.Cols - 1
        GridOAProd.TextMatrix(1, z) = " "
    Next
    GridOAProd.MergeRow(4) = True
    
    For z = 1 To Gridsales.Cols - 1
        Gridsales.TextMatrix(0, z) = " "
    Next
    Gridsales.MergeRow(0) = True
    For z = 1 To GridOAProd.Cols - 1
        GridOAProd.TextMatrix(0, z) = " "
    Next
    GridOAProd.MergeRow(0) = True
    
End Function
Private Sub Command3_Click()
    GridFittings.Clear
    Gridsales.Clear
    GridOA.Clear
    GridDom.Clear
    Grid.Clear
    GridPO.Clear
    GridFittings.Visible = False: GridHR.Visible = False:    frmmain.StatusBar1.Panels(1).text = "PO BOOKING (RM)"
    GridDom.Visible = True
    Grid.Visible = False
    GridOA.Visible = True
    GridPO.Visible = False
    GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    GridOA.Clear
    Gridsales.Clear
    Gridsales.Rows = 2
    Gridsales.Cols = 5
    GridOA.Rows = 2
    GridDom.Clear
    GridDom.Rows = 2
    Gridsales.ScrollBars = flexScrollBarBoth
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim n As Integer, m As Integer
    mYearCode = GetYearCode(Now)
    'PicPurch.Visible = False
    'picSales.Visible = True
    Gridsales.Clear
    GridOA.Clear
    GridOAProd.Clear
    Dim mOatype As String
    mOatype = ReadFile1(App.Path + "\TfatPOType.inf")
    
    mStr = " Select " _
    & " Round(isnull(Sum(Qty),0),0) as Qty,Round(isnull(Sum(isnull(Ordersstk.Qty,0)*isnull(Rate,0)),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then isnull(Abs(Qty),0) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then isnull(Abs(Qty*rate),0) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Branch = 'Ho' And Type in  (" + mOatype + ") " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0 And Subtype = 'OP' And Ordersstk.Code in ('SSPS','S.S. ROUND BAR','S.S.R.Bar','SSTS','S.S.BRIGHTBAR','S.S.COIL')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Cols = 6
    Gridsales.Rows = 4
    Gridsales.FixedRows = 3
    Gridsales.Col = 0
    Gridsales.Row = 0
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 11
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Dim i As Integer
    For i = 1 To 3
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    GridPO.GridLinesFixed = flexGridInset
    GridFittings.GridLinesFixed = flexGridInset
    Gridsales.TextMatrix(0, 1) = "CURRENT YEAR"
    Gridsales.TextMatrix(0, 2) = "CURRENT YEAR"
    Gridsales.TextMatrix(0, 3) = "CURRENT YEAR"
    Gridsales.Col = 2
    Gridsales.Row = 0
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(0) = True
    
    Gridsales.TextMatrix(1, 1) = " "
    Gridsales.TextMatrix(1, 2) = "Qty"
    Gridsales.TextMatrix(1, 3) = "Value"
    Gridsales.TextMatrix(1, 4) = "Qty"
    Gridsales.TextMatrix(1, 5) = "Value"
    
    Gridsales.TextMatrix(0, 4) = "CURRENT MONTH"
    Gridsales.TextMatrix(0, 5) = "CURRENT MONTH"
    Gridsales.Col = 4
    Gridsales.Row = 0
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(0) = True
    For i = 3 To 4
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    For i = 1 To 2
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
    Next
    For i = 0 To 1
        Gridsales.Row = i
        Gridsales.Col = 0
        Gridsales.CellBackColor = vbWhite
        Gridsales.Col = 1
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 2
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 3
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 4
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 5
        Gridsales.CellBackColor = &HC0FFC0
    Next
    
    Gridsales.FixedRows = 0
    Gridsales.Rows = Gridsales.Rows + 1
    Gridsales.TextMatrix(1, 0) = "Order Booking"
    Gridsales.Col = 0
    Gridsales.Row = 2
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10
    Gridsales.CellForeColor = vbBlack
    Gridsales.GridLinesFixed = flexGridNone
    i = 3
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.TextMatrix(i, 2) = mRs.Fields(0)
            Gridsales.TextMatrix(i, 3) = mRs.Fields(1)
            Gridsales.TextMatrix(i, 4) = mRs.Fields(2)
            Gridsales.TextMatrix(i, 5) = mRs.Fields(3)
            mQty = mQty + mRs.Fields(0)
            mVal = mVal + mRs.Fields(1)
            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
            mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 1
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 2
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 3
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 4
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 5
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next
    Gridsales.Height = Gridsales.Rows * 450
     i = 3
    For n = 1 To 4
        Gridsales.Col = n
        Gridsales.Row = i
        Gridsales.CellAlignment = flexAlignRightBottom
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Dim Y As Integer
    For n = 2 To 2
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = vbWhite
        Next
    Next
    Gridsales.TextMatrix(2, 1) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 2) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 3) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 4) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 5) = "IMPORT & DOMESTIC"
    Gridsales.Col = 1
    Gridsales.Row = 2
    Gridsales.CellAlignment = flexAlignCenterTop
    Gridsales.CellBackColor = vbGreen
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(2) = True
    Gridsales.Row = 1
    Gridsales.Col = 1
    Gridsales.CellBackColor = &HC0FFC0
    Gridsales.CellFontBold = True
    Gridsales.Width = frmmain.Width / 2
    
    
    mYearCode = GetYearCode(Now)
    mOatype = ReadFile1(App.Path + "\TfatPOType.inf")
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (" + mOatype + ") And  Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "' And Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','S.S.COIL')  And Branch = 'HO'   Group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = 5
    
    Gridsales.Rows = 10
      Gridsales.TextMatrix(5, 1) = "SSPS"
        Gridsales.TextMatrix(6, 1) = "S.S.ROUND BAR"
           Gridsales.TextMatrix(7, 1) = "SSTS"
                Gridsales.TextMatrix(8, 1) = "S.S.BRIGHTBAR"
                Gridsales.TextMatrix(9, 1) = "S.S.COIL"
                           
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                Gridsales.TextMatrix(5, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(5, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(5, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(5, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S. ROUND BAR" Or mRs.Fields(0) = "S.S.ROUND BAR" Then
                Gridsales.TextMatrix(6, 2) = Val(Gridsales.TextMatrix(6, 2)) + Val(mRs.Fields(1))
                Gridsales.TextMatrix(6, 3) = Val(Gridsales.TextMatrix(6, 3)) + mRs.Fields(2)
                Gridsales.TextMatrix(6, 4) = Val(Gridsales.TextMatrix(6, 4)) + mRs.Fields(3)
                Gridsales.TextMatrix(6, 5) = Val(Gridsales.TextMatrix(6, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Then
                Gridsales.TextMatrix(7, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(7, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(7, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(7, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.BRIGHTBAR" Then
                Gridsales.TextMatrix(8, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(8, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(8, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(8, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.COIL" Then
                Gridsales.TextMatrix(9, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(9, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(9, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(9, 5) = mRs.Fields(4)
            End If
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    Gridsales.Rows = Gridsales.Rows + 1
    i = Gridsales.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatPOType.inf")
    mStr = "Select 'Flanges',isnull(Round(Sum(Qty),0),0) as Qty,isnull(Round(Sum(Qty*rate),0),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (" + mOatype + ") And  Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "' And Code like 'SSFC%' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Gridsales.TextMatrix(i, 1) = "Flanges"
        Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            
    Else
        Gridsales.TextMatrix(i, 1) = "Flanges"
    End If
    mRs.Close
    m = 0
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    Gridsales.Height = Gridsales.Rows * 500
    
    'EXPORT PO
    mOatype = ReadFile1(App.Path + "\TfatPOImport.inf")
    Gridsales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    Gridsales.Left = 100
    GridOA.Cols = 8
    GridOA.Rows = 4
    GridOA.Col = 0
    GridOA.Row = 0
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 11
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontName = "Tahoma"
    GridOA.CellFontUnderline = True
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.Width = Gridsales.Width
    GridOA.Left = Gridsales.Width
    GridOA.Top = Gridsales.Top
    GridOA.Cols = Gridsales.Cols
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    GridOA.TextMatrix(0, 1) = "CURRENT YEAR"
    GridOA.TextMatrix(0, 2) = "CURRENT YEAR"
    GridOA.TextMatrix(0, 3) = "CURRENT YEAR"
    GridOA.Col = 2
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    GridOA.TextMatrix(1, 1) = "Code"
    GridOA.TextMatrix(1, 2) = "Qty"
    GridOA.TextMatrix(1, 3) = "Value"
    GridOA.TextMatrix(0, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(0, 5) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 4) = "Qty"
    GridOA.TextMatrix(1, 5) = "Value"
    GridOA.Row = 1
    GridOA.Col = 1
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 2
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 3
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 4
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 5
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    
    
    GridOA.TextMatrix(2, 1) = "IMPORT "
    GridOA.TextMatrix(2, 2) = "IMPORT "
    GridOA.TextMatrix(2, 3) = "IMPORT "
    GridOA.TextMatrix(2, 4) = "IMPORT "
    GridOA.TextMatrix(2, 5) = "IMPORT "
    GridOA.TextMatrix(2, 0) = "-"
    GridOA.MergeRow(2) = True
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 2
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    
    
    
    GridOA.Col = 4
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellBackColor = &HC0FFC0
    GridOA.CellFontBold = True
    'GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    
    For i = 1 To GridOA.Cols - 1
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 8
        GridOA.CellForeColor = vbBlack
    Next
    GridOA.Rows = GridOA.Rows + 1
    GridOA.Col = 0
    GridOA.Row = 2
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 10
    GridOA.CellForeColor = vbBlack
   
    GridOA.FixedRows = 1
   ' GridOA.GridLinesFixed = flexGridNone
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in  (" + mOatype + ")   And Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "' And Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','S.S.COIL')  And Branch = 'HO'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    
    GridOA.Width = frmmain.Width - 600
        
    GridOA.Rows = 4
  '  GridOA.Rows = 24
    GridOA.Top = Gridsales.Top
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(3, 1) = "TOTAL"
            GridOA.Row = 3
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(3, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(3, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(3, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(3, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            'mQty = mQty + mRs.Fields(0)
            'mVal = mVal + mRs.Fields(1)
            'mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
            'mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in  (" + mOatype + ")   And Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "' And Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','S.S.COIL') And  Branch = 'HO' Group by code "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.Rows = 10
      GridOA.TextMatrix(5, 1) = "SSPS"
                GridOA.TextMatrix(6, 1) = "S.S.ROUND BAR"
                GridOA.TextMatrix(7, 1) = "SSTS"
                GridOA.TextMatrix(8, 1) = "S.S.BRIGHTBAR"
                GridOA.TextMatrix(9, 1) = "S.S.COIL"
              
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOA.TextMatrix(5, 2) = mRs.Fields(1)
                GridOA.TextMatrix(5, 3) = mRs.Fields(2)
                GridOA.TextMatrix(5, 4) = mRs.Fields(3)
                GridOA.TextMatrix(5, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.ROUND BAR" Or mRs.Fields(0) = "S.S. ROUND BAR" Then
                GridOA.TextMatrix(6, 2) = Val(GridOA.TextMatrix(6, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(6, 3) = Val(GridOA.TextMatrix(6, 3)) + mRs.Fields(2)
                GridOA.TextMatrix(6, 4) = Val(GridOA.TextMatrix(6, 4)) + mRs.Fields(3)
                GridOA.TextMatrix(6, 5) = Val(GridOA.TextMatrix(6, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Then
                GridOA.TextMatrix(7, 2) = mRs.Fields(1)
                GridOA.TextMatrix(7, 3) = mRs.Fields(2)
                GridOA.TextMatrix(7, 4) = mRs.Fields(3)
                GridOA.TextMatrix(7, 5) = mRs.Fields(4)
            'S.S.BRIGHTBAR
            ElseIf mRs.Fields(0) = "S.S.BRIGHTBAR" Then
                GridOA.TextMatrix(8, 2) = mRs.Fields(1)
                GridOA.TextMatrix(8, 3) = mRs.Fields(2)
                GridOA.TextMatrix(8, 4) = mRs.Fields(3)
                GridOA.TextMatrix(8, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.COIL" Then
                GridOA.TextMatrix(9, 2) = mRs.Fields(1)
                GridOA.TextMatrix(9, 3) = mRs.Fields(2)
                GridOA.TextMatrix(9, 4) = mRs.Fields(3)
                GridOA.TextMatrix(9, 5) = mRs.Fields(4)
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridOA.Rows = GridOA.Rows + 1
    i = GridOA.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatPOImport.inf")
    mStr = "Select 'Flanges',Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (" + mOatype + ") And  Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "' And Code like 'SSFC%' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        GridOA.TextMatrix(i, 1) = "Flanges"
        GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            
    Else
        GridOA.TextMatrix(i, 1) = "Flanges"
    End If
    mRs.Close
    

    'GridOA.Rows = Gridsales.Rows
        
    'DOMESTIC Setup diff
    GridDom.Cols = 6
    GridDom.Rows = 4
    GridDom.FixedRows = 3
    GridDom.Col = 0
    GridDom.Row = 0
    GridDom.CellFontBold = True
    GridDom.CellFontSize = 11
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontName = "Tahoma"
    GridDom.CellFontUnderline = True
    GridDom.ColWidth(0) = 1600
    GridDom.RowHeight(0) = 450
    For i = 1 To 3
        GridDom.Col = i
        GridDom.Row = 0
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
    Next
    GridDom.TextMatrix(0, 1) = "CURRENT YEAR"
    GridDom.TextMatrix(0, 2) = "CURRENT YEAR"
    GridDom.TextMatrix(0, 3) = "CURRENT YEAR"
    GridDom.Col = 2
    GridDom.Row = 0
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontBold = True
    GridDom.MergeCells = flexMergeFree
    GridDom.MergeRow(0) = True
    
    GridDom.TextMatrix(1, 1) = " "
    GridDom.TextMatrix(1, 2) = "Qty"
    GridDom.TextMatrix(1, 3) = "Value"
    GridDom.TextMatrix(1, 4) = "Qty"
    GridDom.TextMatrix(1, 5) = "Value"
    GridDom.TextMatrix(0, 4) = "CURRENT MONTH"
    GridDom.TextMatrix(0, 5) = "CURRENT MONTH"
    GridDom.Col = 4
    GridDom.Row = 0
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontBold = True
    GridDom.MergeCells = flexMergeFree
    GridDom.MergeRow(0) = True
    For i = 1 To 4
        GridDom.Col = i
        GridDom.Row = 0
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
    Next
    For i = 1 To GridDom.Cols - 1
        GridDom.Col = i
        GridDom.Row = 1
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 8
        GridDom.CellForeColor = vbBlack
    Next
    For i = 0 To 1
        GridDom.Row = i
        GridDom.Col = 0
        GridDom.CellBackColor = vbWhite
        GridDom.Col = 1
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 2
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 3
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 4
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 5
        GridDom.CellBackColor = &HC0FFC0
    Next
    
    GridDom.FixedRows = 1
    GridDom.GridLinesFixed = flexGridNone
    
    GridDom.Rows = 5
    GridDom.TextMatrix(2, 1) = "DOMESTIC "
    GridDom.TextMatrix(2, 2) = "DOMESTIC "
    GridDom.TextMatrix(2, 3) = "DOMESTIC "
    GridDom.TextMatrix(2, 4) = "DOMESTIC "
    GridDom.TextMatrix(2, 5) = "DOMESTIC "
    GridDom.TextMatrix(2, 0) = "-"
    GridDom.MergeRow(2) = True
    'Dim n As Integer
    For n = 1 To 5
        GridDom.Col = n
        GridDom.Row = 2
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
        GridDom.CellBackColor = vbGreen
    Next
    
    mOatype = ReadFile1(App.Path + "\TfatPODom.Inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in  (" + mOatype + ")   And Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "' And Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','s.s.COIL') And  Branch = 'HO' "
    i = 3
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridDom.TextMatrix(i, 1) = "TOTAL"
            GridDom.Row = i
            GridDom.Col = 1
            GridDom.CellBackColor = &H8000000F
            GridDom.CellFontBold = True
            GridDom.Row = i
            GridDom.Col = 2
            GridDom.CellBackColor = &H8000000F
            GridDom.CellFontBold = True
            GridDom.Row = i
            GridDom.Col = 3
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.Row = i
            GridDom.Col = 4
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.Row = i
            GridDom.Col = 5
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridDom.Rows = GridDom.Rows + 5
    i = 5
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (" + mOatype + ")  And Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "' And Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','s.s.COIL') And  Branch = 'HO' Group by Code "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
      GridDom.TextMatrix(i, 1) = "SSPS"
        GridDom.TextMatrix(i + 1, 1) = "S.S.ROUND BAR"
                GridDom.TextMatrix(i + 2, 1) = "SSTS"
                GridDom.TextMatrix(i + 3, 1) = "S.S.BRIGHTBAR"
                GridDom.TextMatrix(i + 4, 1) = "S.S.COIL"
                      
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridDom.TextMatrix(i, 2) = mRs.Fields(1)
                GridDom.TextMatrix(i, 3) = mRs.Fields(2)
                GridDom.TextMatrix(i, 4) = mRs.Fields(3)
                GridDom.TextMatrix(i, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.ROUND BAR" Or mRs.Fields(0) = "S.S. ROUND BAR" Then
                GridDom.TextMatrix(i + 1, 2) = Val(GridDom.TextMatrix(i + 1, 2)) + Val(mRs.Fields(1))
                GridDom.TextMatrix(i + 1, 3) = Val(GridDom.TextMatrix(i + 1, 3)) + mRs.Fields(2)
                GridDom.TextMatrix(i + 1, 4) = Val(GridDom.TextMatrix(i + 1, 4)) + mRs.Fields(3)
                GridDom.TextMatrix(i + 1, 5) = Val(GridDom.TextMatrix(i + 1, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Then
                GridDom.TextMatrix(i + 2, 2) = mRs.Fields(1)
                GridDom.TextMatrix(i + 2, 3) = mRs.Fields(2)
                GridDom.TextMatrix(i + 2, 4) = mRs.Fields(3)
                GridDom.TextMatrix(i + 2, 5) = mRs.Fields(4)
            'S.S.BRIGHTBAR
            ElseIf mRs.Fields(0) = "S.S.BRIGHTBAR" Then
                GridDom.TextMatrix(i + 3, 2) = mRs.Fields(1)
                GridDom.TextMatrix(i + 3, 3) = mRs.Fields(2)
                GridDom.TextMatrix(i + 3, 4) = mRs.Fields(3)
                GridDom.TextMatrix(i + 3, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.COIL" Then
                GridDom.TextMatrix(i + 4, 2) = mRs.Fields(1)
                GridDom.TextMatrix(i + 4, 3) = mRs.Fields(2)
                GridDom.TextMatrix(i + 4, 4) = mRs.Fields(3)
                GridDom.TextMatrix(i + 4, 5) = mRs.Fields(4)
            's.s.COIL
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridDom.Rows = GridDom.Rows + 1
    i = GridDom.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatPODom.inf")
    mStr = "Select 'Flanges',Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (" + mOatype + ") And  Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "' And Code like 'SSFC%' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        GridDom.TextMatrix(i, 1) = "Flanges"
        GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            
    Else
        GridDom.TextMatrix(i, 1) = "Flanges"
    End If
    mRs.Close
    
    
    
    GridDom.Rows = Gridsales.Rows
     
     
     
    m = 0
    For n = 1 To GridDom.Cols - 1
        GridDom.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridDom.Width = m
    m = 0
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridDom.Height = GridDom.Rows * 500
    GridDom.Top = 0
    GridDom.ColWidth(0) = 0
    GridOA.Width = m
    GridOA.Height = GridOA.Rows * 500
    GridOA.Top = 0
    Gridsales.Top = 0
    GridOA.Left = CmdOABook.Width + 250
    GridOA.ColWidth(0) = 0
    GridDom.Left = GridOA.Width + CmdOABook.Width + 800
    Gridsales.Height = Gridsales.Rows * 450
    Gridsales.FixedRows = 1
    GridOA.Gridlines = flexGridFlat
    Gridsales.Gridlines = flexGridFlat
    GridOAProd.Visible = False
    Gridsales.Left = GridDom.Width + GridOA.Width + CmdOABook.Width + 1500
   ' GridSales.Left = 500
    Gridsales.Width = m
    For m = 0 To Gridsales.Cols - 1
            Gridsales.Col = m
            Gridsales.Row = 0
            Gridsales.CellBackColor = vbWhite
    Next
    Gridsales.Visible = True
    GridOA.Rows = Gridsales.Rows
    GridDom.Rows = Gridsales.Rows
    GridOA.Height = Gridsales.Height + 100
    GridDom.Height = Gridsales.Height + 100
    'fff123
    GetFittingBookingPO
    'getwidth
End Sub

Private Sub Command4_Click()
GridFittings.Clear
    Gridsales.Clear
    GridOA.Clear
    GridDom.Clear
    Grid.Clear
    GridPO.Clear
    GridFittings.Visible = False: GridHR.Visible = False:    frmmain.StatusBar1.Panels(1).text = "PO PENDING (RM)"
    GridDom.Visible = True
    Grid.Visible = False
    GridOA.Visible = True
    GridPO.Visible = False
    Gridsales.ScrollBars = flexScrollBarBoth
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim n As Integer, m As Integer
    mYearCode = GetYearCode(Now)
    'PicPurch.Visible = False
    'picSales.Visible = True
    Gridsales.Clear
    GridOA.Clear
    GridOAProd.Clear
    GridOA.Clear
    Gridsales.Clear
    Gridsales.Rows = 2
    Gridsales.Cols = 5
    GridOAProd.FixedCols = 0
    Gridsales.FixedCols = 0
    Gridsales.Visible = True
    GridOA.Rows = 2
    GridDom.Clear
    GridDom.Rows = 2
    Dim mOatype As String
    mOatype = ReadFile1(App.Path + "\TfatPOType.inf")
    
    If FindValue("Select Isnull(Name,'') From Sysobjects Where Name = 'TmpDataPO'") <> "" Then
        CnnDatabase.Execute "Drop table TmpDataPO "
    End If
    
    mStr = " Select  Ordersstk.YearCode,Ordersstk.Type,Ordersstk.Prefix,Ordersstk.Srl," _
        & " Ordersstk.Sno,Ordersstk.Code,Round(Ordersstk.Qty,3) as Qty,Round(Ordersstk.Qty2,3) as Qty2, " _
        & " Round(Ordersstk.pending,3) as Pending,Round(Orders.Qty,3) as OAQty,Ordersstk.Docdate,Master.Name, " _
        & " 0 as RecQty,Ordersstk.DeliveryDate,AddonOP.F040,Ordersstk.Pending*Ordersstk.Rate as Amt,0 as TrQty,0 as TRAMT " _
        & " into TmpDataPO From Ordersstk  Inner Join orders on Orders.Branch = Ordersstk.Branch and " _
        & " Orders.YearCode = Ordersstk.YearCode and Orders.Type = Ordersstk.Type and " _
        & " Orders.Prefix = Ordersstk.Prefix and Orders.Srl = Ordersstk.Srl  Left Join AddonOP on Orders.Branch = AddonOP.Branch and " _
        & " Orders.YearCode = AddOnOp.YearCode And Orders.Type = AddOnOp.Type And Orders.Prefix = AddOnOp.Prefix And Orders.srl = AddOnOp.srl " _
        & "  Inner Join master on Master.Code = Orders.COde  Inner Join doctypes on Doctypes.Code = Ordersstk.Type And Doctypes.branch = Ordersstk.Branch " _
        & "  Where Ordersstk.docdate Between '01-Apr-2013' and GetDate() And Ordersstk.closeflag=0 And Ordersstk.cancflag=0 And Ordersstk.Code  in  ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','S.S.COIL') " _
        & "  And Ordersstk.Subtype ='OP' And Doctypes.Code in " _
        & " (" + mOatype + ") Group By Ordersstk.Docdate,Ordersstk.YearCode,Ordersstk.Type,Ordersstk.Prefix,Ordersstk.Srl,Ordersstk.Sno,Ordersstk.Code,Ordersstk.Qty,Ordersstk.Qty2, " _
        & " Ordersstk.pending,Orders.Qty,Ordersstk.Docdate,Master.Name,Ordersstk.DeliveryDate,Ordersstk.Rate, " _
        & " AddOnOp.F040 , Ordersstk.Docdate "
      
    CnnDatabase.Execute mStr
    
    mStr = " Update TmpDataPO Set TrQty = Isnull((Select Sum(Qty) from Stock S Where S.Ordnumber = TmpDataPO.YearCode+TmpDataPO.Type+TmpDataPO.Prefix+TmpDataPO.Sno+TmpDataPO.srl And S.Subtype ='IC' and Left(s.Authorise,1)='N'),0) "
    CnnDatabase.Execute mStr
    
    
    mStr = " Update TmpDataPO Set TRAMT  = Isnull((Select Sum(Amt) from Stock S Where S.Ordnumber = TmpDataPO.YearCode+TmpDataPO.Type+TmpDataPO.Prefix+TmpDataPO.Sno+TmpDataPO.srl And S.Subtype ='IC' and Left(s.Authorise,1)='N'),0)"
    CnnDatabase.Execute mStr
    
    If FindValue("Select Isnull(Name,'') From Sysobjects Where Name = 'TmpDataPO1'") <> "" Then
        CnnDatabase.Execute "Drop table TmpDataPO1 "
    End If
    
    
    mStr = " Select Code,Type,name,Srl , Convert(varchar(10),Docdate,103) as docdate, f040 , Convert(Varchar(10),DeliveryDate,103) as Link," _
            & " SUM(Qty) as OQty,SUM(Qty2) as OQty2,Case When SUM(Pending)>0 then Sum(Pending) Else 0 End as OPending,OAQty,SUM(recQty) as GRNQty,case when SUM(Amt)<0 then 0 else Sum(Amt) End as PendingAmount,Sum(trQty) as TrQty,SUM(TRAMT) as TRAmT into TmpDataPO1 from TmpDataPO " _
            & " Group By Srl,f040,OAQty,DeliveryDate,Docdate,name,type,Code  having (Sum(Pending)>0 or sum(trQty)>0) "
    
    CnnDatabase.Execute mStr
    
    Gridsales.Cols = 6
    Gridsales.Rows = 4
    Gridsales.FixedRows = 3
    Gridsales.Col = 0
    Gridsales.Row = 0
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 11
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 450
    Dim i As Integer
    For i = 1 To 3
        Gridsales.Col = i
        Gridsales.Row = 0
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Gridsales.TextMatrix(0, 1) = "AS ON DATE "
    Gridsales.TextMatrix(0, 2) = "AS ON DATE "
    Gridsales.TextMatrix(0, 3) = "AS ON DATE "
    Gridsales.Col = 2
    Gridsales.Row = 0
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(0) = True
    
    Gridsales.TextMatrix(1, 1) = " "
    Gridsales.TextMatrix(1, 2) = "Pending Qty"
    Gridsales.TextMatrix(1, 3) = "Value"
    Gridsales.TextMatrix(1, 4) = "Transist Qty"
    Gridsales.TextMatrix(1, 5) = "Value"
    Gridsales.TextMatrix(0, 4) = "AS ON DATE "
    Gridsales.TextMatrix(0, 5) = "AS ON DATE "
    Gridsales.Col = 4
    Gridsales.Row = 0
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(0) = True
    For i = 1 To 4
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
    Next
    For i = 0 To 1
        Gridsales.Row = i
        Gridsales.Col = 0
        Gridsales.CellBackColor = vbWhite
        Gridsales.Col = 1
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 2
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 3
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 4
        Gridsales.CellBackColor = &HC0FFC0
        Gridsales.Col = 5
        Gridsales.CellBackColor = &HC0FFC0
    Next
    
    
    Gridsales.FixedRows = 1
    Gridsales.Rows = Gridsales.Rows + 1
    Gridsales.Col = 0
    Gridsales.Row = 2
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10
    Gridsales.CellForeColor = vbBlack
    Gridsales.GridLinesFixed = flexGridNone
    i = 3
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    mStr = " Select isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 " _
           & "   having (Sum(OPending)>0 or Sum(trqty)>0) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.TextMatrix(i, 2) = Round(mRs.Fields(0), 0)
            Gridsales.TextMatrix(i, 3) = Round(mRs.Fields(1), 0)
            Gridsales.TextMatrix(i, 4) = mRs.Fields(2)
            Gridsales.TextMatrix(i, 5) = mRs.Fields(3)
            mQty = mQty + mRs.Fields(0)
            mVal = mVal + mRs.Fields(1)
            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
            mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 1
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            
            Gridsales.Row = i
            Gridsales.Col = 2
            Gridsales.CellBackColor = &H8000000F
            Gridsales.CellFontBold = True
            Gridsales.Row = i
            Gridsales.Col = 3
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 4
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            Gridsales.Row = i
            Gridsales.Col = 5
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &H8000000F
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1700
    Next
    i = 3
    For n = 1 To 5
        Gridsales.Col = n
        Gridsales.Row = i
        Gridsales.CellAlignment = flexAlignRightBottom
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    Dim Y As Integer
    For n = 2 To 2
        For Y = 1 To Gridsales.Cols - 1
            Gridsales.Col = Y
            Gridsales.Row = n
            Gridsales.CellBackColor = vbWhite
        Next
    Next
    Gridsales.TextMatrix(2, 1) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 2) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 3) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 4) = "IMPORT & DOMESTIC"
    Gridsales.TextMatrix(2, 5) = "IMPORT & DOMESTIC"
    Gridsales.Col = 1
    Gridsales.Row = 2
    Gridsales.CellAlignment = flexAlignCenterTop
    Gridsales.CellBackColor = vbGreen
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(2) = True
    Gridsales.Row = 1
    Gridsales.Col = 1
    Gridsales.CellBackColor = &HC0FFC0
    Gridsales.CellFontBold = True
    Gridsales.Width = frmmain.Width / 2
    
    
    mStr = " Select Code,isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code in ('SSTS','SSPS','S.S. ROUND BAR','S.S.ROUND BAR','S.S.BRIGHTBAR','s.s.COIL') " _
           & "  Group By Code having (Sum(OPending)>0 or Sum(TrQty)>0) "
    
    'mStr = "Select Code,Round(Sum(PENDING),3) as Qty,Round(Sum(PENDING*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then PENDING Else 0 End),3) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then PENDING*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (" + mOAType + ") And  Cancflag =0 And closeflag =0 And Subtype ='OP'  And Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR')  And  Pending>0   And Docdate>='01-Apr-2013' Group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = 5
    Gridsales.Rows = 10
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                Gridsales.TextMatrix(5, 2) = Round(mRs.Fields(1), 0)
                Gridsales.TextMatrix(5, 3) = Round(mRs.Fields(2), 0)
                Gridsales.TextMatrix(5, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(5, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S. ROUND BAR" Or mRs.Fields(0) = "S.S.ROUND BAR" Then
                Gridsales.TextMatrix(6, 2) = Val(Gridsales.TextMatrix(6, 2)) + Round(Val(mRs.Fields(1)), 0)
                Gridsales.TextMatrix(6, 3) = Val(Gridsales.TextMatrix(6, 3)) + Round(mRs.Fields(2), 0)
                Gridsales.TextMatrix(6, 4) = Val(Gridsales.TextMatrix(6, 4)) + mRs.Fields(3)
                Gridsales.TextMatrix(6, 5) = Val(Gridsales.TextMatrix(6, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Then
                Gridsales.TextMatrix(7, 2) = Round(mRs.Fields(1), 0)
                Gridsales.TextMatrix(7, 3) = Round(mRs.Fields(2), 0)
                Gridsales.TextMatrix(7, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(7, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.BRIGHTBAR" Then
                Gridsales.TextMatrix(8, 2) = Round(mRs.Fields(1), 0)
                Gridsales.TextMatrix(8, 3) = Round(mRs.Fields(2), 0)
                Gridsales.TextMatrix(8, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(8, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.COIL" Then
                Gridsales.TextMatrix(9, 2) = Round(mRs.Fields(1), 0)
                Gridsales.TextMatrix(9, 3) = Round(mRs.Fields(2), 0)
                Gridsales.TextMatrix(9, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(9, 5) = mRs.Fields(4)
            's.s.COIL
            End If
            mRs.MoveNext
        Loop

    End If
    mRs.Close
    Gridsales.TextMatrix(5, 1) = "SSPS"
    Gridsales.TextMatrix(6, 1) = "S.S.ROUND BAR"
                Gridsales.TextMatrix(7, 1) = "SSTS"
                Gridsales.TextMatrix(8, 1) = "S.S.BRIGHTBAR"
                Gridsales.TextMatrix(9, 1) = "S.S.COIL"
                            
    
    
    Gridsales.Rows = Gridsales.Rows + 1
    i = Gridsales.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatPO.inf")
    mStr = " Select 'Flanges',isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code Like 'SSFC%' " _
           & "   having (Sum(OPending)>0 or Sum(TrQty)>0) "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Gridsales.TextMatrix(i, 1) = "Flanges"
        Gridsales.TextMatrix(i, 2) = mRs.Fields(1)
                Gridsales.TextMatrix(i, 3) = mRs.Fields(2)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
            
    Else
        Gridsales.TextMatrix(i, 1) = "Flanges"
    End If
    mRs.Close
    
    
    
    m = 0
    For n = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(n) = 1700
        m = m + 1700
    Next
    
    Gridsales.Height = Gridsales.Rows * 500
    Gridsales.ColWidth(0) = 0
    Gridsales.Left = CmdOABook.Width + 500
    
    Gridsales.Height = Gridsales.Rows * 450
    
    'Partywise PO pending dom and imp
    mStr = " Select Name ,isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code in ('SSTS','SSPS','S.S. ROUND BAR','S.S.ROUND BAR','s.s.COIL') " _
    & "  Group By Name having (Sum(OPending)>0 or Sum(TrQty)>0)  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    i = i + 1
    Gridsales.Rows = Gridsales.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
                Gridsales.TextMatrix(i, 2) = Round(mRs.Fields(1), 0)
                Gridsales.TextMatrix(i, 3) = Round(mRs.Fields(2), 0)
                Gridsales.TextMatrix(i, 4) = mRs.Fields(3)
                Gridsales.TextMatrix(i, 5) = mRs.Fields(4)
                i = i + 1
                Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop

    End If
    mRs.Close
    
    'IMPORT PO
    GridOAProd.ColWidth(0) = 0
    Gridsales.Left = 100
    GridOA.Cols = 8
    GridOA.Rows = 4
    GridOA.Col = 0
    GridOA.Row = 0
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 11
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontName = "Tahoma"
    GridOA.CellFontUnderline = True
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.Width = Gridsales.Width
    GridOA.Left = Gridsales.Width
    GridOA.Top = Gridsales.Top
    GridOA.Cols = Gridsales.Cols
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    GridOA.TextMatrix(0, 2) = "AS ON DATE "
    GridOA.TextMatrix(0, 2) = "AS ON DATE "
    GridOA.TextMatrix(0, 3) = "AS ON DATE "
    GridOA.Col = 2
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True
    GridOA.TextMatrix(1, 1) = "Code"
    GridOA.TextMatrix(1, 2) = "Pending Qty"
    GridOA.TextMatrix(1, 3) = "Value"
    GridOA.TextMatrix(0, 4) = "AS ON DATE "
    GridOA.TextMatrix(0, 5) = "AS ON DATE "
    GridOA.TextMatrix(1, 4) = "Transist Qty"
    GridOA.TextMatrix(1, 5) = "Value"
    GridOA.Row = 1
    GridOA.Col = 1
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 2
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 3
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 4
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1
    GridOA.Col = 5
    GridOA.CellBackColor = &HC0FFC0
    GridOA.Row = 1


    GridOA.TextMatrix(2, 1) = "IMPORT "
    GridOA.TextMatrix(2, 2) = "IMPORT "
    GridOA.TextMatrix(2, 3) = "IMPORT "
    GridOA.TextMatrix(2, 4) = "IMPORT "
    GridOA.TextMatrix(2, 5) = "IMPORT "
    GridOA.TextMatrix(2, 0) = "-"
    GridOA.MergeRow(2) = True
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 2
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next



    GridOA.Col = 4
    GridOA.Row = 0
    GridOA.CellForeColor = vbBlack
    GridOA.CellBackColor = &HC0FFC0
    GridOA.CellFontBold = True
    'GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(0) = True

    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 0
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    For i = 1 To GridOA.Cols - 1
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 8
        GridOA.CellForeColor = vbBlack
    Next
    GridOA.Rows = GridOA.Rows + 1
    GridOA.Col = 0
    GridOA.Row = 2
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 10
    GridOA.CellForeColor = vbBlack

    GridOA.FixedRows = 1
   ' GridOA.GridLinesFixed = flexGridNone
   
    mOatype = ReadFile1(App.Path + "\TfatPOImport.inf")

    
    mStr = " Select isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','s.s.COIL') And Type in (" + mOatype + ") " _
           & " having (Sum(OPending)>0 or Sum(TrQty)>0)  "
   
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly

    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone

    GridOA.Width = frmmain.Width - 600

    GridOA.Rows = 4
   ' GridOA.Rows = 24
    GridOA.Top = Gridsales.Top
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(3, 1) = "TOTAL"
            GridOA.Row = 3
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 3
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 3
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(3, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, Round(mRs.Fields(0), 0))
            GridOA.TextMatrix(3, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, Round(mRs.Fields(1), 0))
            GridOA.TextMatrix(3, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(3, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            'mQty = mQty + mRs.Fields(0)
            'mVal = mVal + mRs.Fields(1)
            'mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
            'mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            mRs.MoveNext
        Loop
    End If
    mRs.Close



    'mStr = "Select Code,Round(Sum(PENDING),0) as Qty,Round(Sum(PENDING*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then PENDING Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then PENDING*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in  (" + mOAType + ")   And Cancflag =0 And closeflag =0 And Subtype ='OP' And Pending>0 And Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR') And Docdate>='01-Apr-2013' Group by code "
    mStr = " Select Code,isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','s.s.COIL') And Type in (" + mOatype + ") " _
           & " Group By Code having (Sum(OPending)>0 or Sum(trQty)>0)  "
   
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly

    GridOA.Rows = 10
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOA.TextMatrix(5, 2) = Round(mRs.Fields(1), 0)
                GridOA.TextMatrix(5, 3) = Round(mRs.Fields(2), 0)
                GridOA.TextMatrix(5, 4) = mRs.Fields(3)
                GridOA.TextMatrix(5, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.ROUND BAR" Or mRs.Fields(0) = "S.S. ROUND BAR" Then
                GridOA.TextMatrix(6, 2) = Val(GridOA.TextMatrix(6, 2)) + Round(Val(mRs.Fields(1)), 0)
                GridOA.TextMatrix(6, 3) = Val(GridOA.TextMatrix(6, 3)) + Round(mRs.Fields(2), 0)
                GridOA.TextMatrix(6, 4) = Val(GridOA.TextMatrix(6, 4)) + mRs.Fields(3)
                GridOA.TextMatrix(6, 5) = Val(GridOA.TextMatrix(6, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Then
                GridOA.TextMatrix(7, 2) = Round(mRs.Fields(1), 0)
                GridOA.TextMatrix(7, 3) = Round(mRs.Fields(2), 0)
                GridOA.TextMatrix(7, 4) = mRs.Fields(3)
                GridOA.TextMatrix(7, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.BRIGHTBAR" Then
                GridOA.TextMatrix(8, 2) = Round(mRs.Fields(1), 0)
                GridOA.TextMatrix(8, 3) = Round(mRs.Fields(2), 0)
                GridOA.TextMatrix(8, 4) = mRs.Fields(3)
                GridOA.TextMatrix(8, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.COIL" Then
                GridOA.TextMatrix(9, 2) = Round(mRs.Fields(1), 0)
                GridOA.TextMatrix(9, 3) = Round(mRs.Fields(2), 0)
                GridOA.TextMatrix(9, 4) = mRs.Fields(3)
                GridOA.TextMatrix(9, 5) = mRs.Fields(4)
            's.s.COIL
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    GridOA.TextMatrix(5, 1) = "SSPS"
                GridOA.TextMatrix(6, 1) = "S.S.ROUND BAR"
                GridOA.TextMatrix(7, 1) = "SSTS"
                GridOA.TextMatrix(8, 1) = "S.S.BRIGHTBAR"
                GridOA.TextMatrix(9, 1) = "S.S.COIL"
                
    
    GridOA.Rows = GridOA.Rows + 1
    i = GridOA.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatPOImport.inf")
    mStr = " Select 'Flanges',isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code Like 'SSFC%' " _
           & "   having (Sum(OPending)>0 or Sum(TrQty)>0) "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        GridOA.TextMatrix(i, 1) = "Flanges"
        GridOA.TextMatrix(i, 2) = mRs.Fields(1)
                GridOA.TextMatrix(i, 3) = mRs.Fields(2)
                GridOA.TextMatrix(i, 4) = mRs.Fields(3)
                GridOA.TextMatrix(i, 5) = mRs.Fields(4)
            
    Else
        GridOA.TextMatrix(i, 1) = "Flanges"
    End If
    mRs.Close
    
    
    
    
    mStr = " Select Name,isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR','SSTS','S.S.BRIGHTBAR','s.s.COIL') And Type in (" + mOatype + ") " _
           & " Group By Name having (Sum(OPending)>0 or Sum(trQty)>0)  "
   
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = mRs.Fields(0)
                GridOA.TextMatrix(i, 2) = Round(mRs.Fields(1), 0)
                GridOA.TextMatrix(i, 3) = Round(mRs.Fields(2), 0)
                GridOA.TextMatrix(i, 4) = mRs.Fields(3)
                GridOA.TextMatrix(i, 5) = mRs.Fields(4)
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop

    End If
    mRs.Close
    
    GridOA.Width = (GridOA.Col * 1700)
'   DOMESTIC Setup diff
    GridDom.Cols = 6
    GridDom.Rows = 4
    GridDom.FixedRows = 3
    GridDom.Col = 0
    GridDom.Row = 0
    GridDom.CellFontBold = True
    GridDom.CellFontSize = 11
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontName = "Tahoma"
    GridDom.CellFontUnderline = True
    GridDom.ColWidth(0) = 1600
    GridDom.RowHeight(0) = 450
    For i = 1 To 3
        GridDom.Col = i
        GridDom.Row = 0
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
    Next
    GridDom.TextMatrix(0, 1) = "AS ON DATE "
    GridDom.TextMatrix(0, 2) = "AS ON DATE "
    GridDom.TextMatrix(0, 3) = "AS ON DATE "
    GridDom.Col = 2
    GridDom.Row = 0
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontBold = True
    GridDom.MergeCells = flexMergeFree
    GridDom.MergeRow(0) = True

    GridDom.TextMatrix(1, 1) = " "
    GridDom.TextMatrix(1, 2) = "Pending Qty"
    GridDom.TextMatrix(1, 3) = "Value"
    GridDom.TextMatrix(1, 4) = "Transist Qty"
    GridDom.TextMatrix(1, 5) = "Value"
    GridDom.TextMatrix(0, 4) = "AS ON DATE "
    GridDom.TextMatrix(0, 5) = "AS ON DATE "
    GridDom.Col = 4
    GridDom.Row = 0
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontBold = True
    GridDom.MergeCells = flexMergeFree
    GridDom.MergeRow(0) = True
    For i = 1 To 5
        GridDom.Col = i
        GridDom.Row = 0
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
    Next
    For i = 1 To GridDom.Cols - 1
        GridDom.Col = i
        GridDom.Row = 1
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 8
        GridDom.CellForeColor = vbBlack
    Next
    For i = 0 To 1
        GridDom.Row = i
        GridDom.Col = 0
        GridDom.CellBackColor = vbWhite
        GridDom.Col = 1
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 2
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 3
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 4
        GridDom.CellBackColor = &HC0FFC0
        GridDom.Col = 5
        GridDom.CellBackColor = &HC0FFC0
    Next

    GridDom.FixedRows = 1
    GridDom.GridLinesFixed = flexGridNone

    GridDom.Rows = 5
    GridDom.TextMatrix(2, 1) = "DOMESTIC "
    GridDom.TextMatrix(2, 2) = "DOMESTIC "
    GridDom.TextMatrix(2, 3) = "DOMESTIC "
    GridDom.TextMatrix(2, 4) = "DOMESTIC "
    GridDom.TextMatrix(2, 5) = "DOMESTIC "
    GridDom.TextMatrix(2, 0) = "-"
    GridDom.MergeRow(2) = True
    'Dim n As Integer
    For n = 1 To 5
        GridDom.Col = n
        GridDom.Row = 2
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
        GridDom.CellBackColor = vbGreen
    Next
    

    mOatype = ReadFile1(App.Path + "\TfatPODom.Inf")
    'mStr = "Select Round(Sum(PENDING),0) as Qty,Round(Sum(PENDING*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then PENDING Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then PENDING*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in  (" + mOAType + ")   And Cancflag =0 And closeflag =0 And Subtype ='OP' And Pending>0  And Code in ('SSPS','S.S. ROUND BAR','S.S.ROUND BAR') And  Branch = 'HO'  And Docdate>='01-Apr-2013'"
    mStr = " Select isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where Type in (" + mOatype + ") " _
           & " having (Sum(OPending)>0 or Sum(TrQty)>0)  "
   
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = 3
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridDom.TextMatrix(3, 1) = "TOTAL"
            GridDom.Row = i
            GridDom.Col = 1
            GridDom.CellBackColor = &H8000000F
            GridDom.CellFontBold = True
            GridDom.Row = i
            GridDom.Col = 2
            GridDom.CellBackColor = &H8000000F
            GridDom.CellFontBold = True
            GridDom.Row = i
            GridDom.Col = 3
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.Row = i
            GridDom.Col = 4
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.Row = i
            GridDom.Col = 5
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, Round(mRs.Fields(0), 0))
            GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, Round(mRs.Fields(1), 0))
            GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close

    GridDom.Rows = GridDom.Rows + 5
    i = 5
    mStr = " Select Code,isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code in ('SSTS','SSPS','S.S. ROUND BAR','S.S.ROUND BAR','S.S.BRIGHTBAR','s.s.COIL') And Type in (" + mOatype + ") " _
           & " Group By Code having (Sum(OPending)>0 or Sum(TrQty)>0)  "
   
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
     If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridDom.TextMatrix(5, 2) = Round(mRs.Fields(1), 0)
                GridDom.TextMatrix(5, 3) = Round(mRs.Fields(2), 0)
                GridDom.TextMatrix(5, 4) = mRs.Fields(3)
                GridDom.TextMatrix(5, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.ROUND BAR" Or mRs.Fields(0) = "S.S. ROUND BAR" Then
                GridDom.TextMatrix(6, 2) = Val(GridDom.TextMatrix(6, 2)) + Round(Val(mRs.Fields(1)), 0)
                GridDom.TextMatrix(6, 3) = Val(GridDom.TextMatrix(6, 3)) + Round(mRs.Fields(2), 0)
                GridDom.TextMatrix(6, 4) = Val(GridDom.TextMatrix(6, 4)) + mRs.Fields(3)
                GridDom.TextMatrix(6, 5) = Val(GridDom.TextMatrix(6, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Then
                GridDom.TextMatrix(7, 2) = Round(mRs.Fields(1), 0)
                GridDom.TextMatrix(7, 3) = Round(mRs.Fields(2), 0)
                GridDom.TextMatrix(7, 4) = mRs.Fields(3)
                GridDom.TextMatrix(7, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.BRIGHTBAR" Then
                GridDom.TextMatrix(8, 2) = Round(mRs.Fields(1), 0)
                GridDom.TextMatrix(8, 3) = Round(mRs.Fields(2), 0)
                GridDom.TextMatrix(8, 4) = mRs.Fields(3)
                GridDom.TextMatrix(8, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "S.S.COIL" Then
                GridDom.TextMatrix(9, 2) = Round(mRs.Fields(1), 0)
                GridDom.TextMatrix(9, 3) = Round(mRs.Fields(2), 0)
                GridDom.TextMatrix(9, 4) = mRs.Fields(3)
                GridDom.TextMatrix(9, 5) = mRs.Fields(4)
            's.s.COIL
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
GridDom.TextMatrix(5, 1) = "SSPS"
                GridDom.TextMatrix(6, 1) = "S.S.ROUND BAR"
                GridDom.TextMatrix(7, 1) = "SSTS"
                GridDom.TextMatrix(8, 1) = "S.S.BRIGHTBAR"
                GridDom.TextMatrix(9, 1) = "S.S.COIL"
                
    GridDom.Rows = GridDom.Rows + 1
    i = GridDom.Rows - 1
    mOatype = ReadFile1(App.Path + "\TfatPODom.inf")
    mStr = " Select 'Flanges',isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code Like 'SSFC%' " _
           & "   having (Sum(OPending)>0 or Sum(TrQty)>0) "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        GridDom.TextMatrix(i, 1) = "Flanges"
        GridDom.TextMatrix(i, 2) = mRs.Fields(1)
                GridDom.TextMatrix(i, 3) = mRs.Fields(2)
                GridDom.TextMatrix(i, 4) = mRs.Fields(3)
                GridDom.TextMatrix(i, 5) = mRs.Fields(4)
            
    Else
        GridDom.TextMatrix(i, 1) = "Flanges"
    End If
    mRs.Close
    
    

    mStr = " Select Name,isnull(SUM(OPending),0) as OPending, Isnull(SUM(PendingAmount),0) as PendingAmount,Sum(isnull(trQty,0)) as TrQty,isnull(SUM(TRAMT),0) as TRAmT from TmpDataPO1 Where  Code in ('SSTS','SSPS','S.S. ROUND BAR','S.S.ROUND BAR','S.S.BRIGHTBAR','s.s.COIL') And Type in (" + mOatype + ") " _
           & " Group By Name having (Sum(OPending)>0 or Sum(TrQty)>0)  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    GridDom.Rows = GridDom.Rows + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = mRs.Fields(0)
                GridDom.TextMatrix(i, 2) = Round(mRs.Fields(1), 0)
                GridDom.TextMatrix(i, 3) = Round(mRs.Fields(2), 0)
                GridDom.TextMatrix(i, 4) = mRs.Fields(3)
                GridDom.TextMatrix(i, 5) = mRs.Fields(4)
                i = i + 1
                GridDom.Rows = GridDom.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    

    GridDom.Rows = Gridsales.Rows
    GridOA.Rows = Gridsales.Rows
    m = 0
    For n = 1 To GridDom.Cols - 1
        GridDom.ColWidth(n) = 1700
        m = m + 1700
    Next
    
    
    GridDom.Width = m
    m = 0
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    'GridOA.ColWidth(1) = 3000
    GridDom.Height = GridDom.Rows * 500
    GridDom.Top = 0
    GridDom.ColWidth(0) = 0
    'GridDom.ColWidth(1) = 3000
    'GridSales.ColWidth(1) = 3000
    
    'GridOA.Rows = 8
    'GridDom.Rows = 8
    'GridSales.Rows = 8
    'GridOA.Width = m + 1400
    GridOA.Height = GridOA.Rows * 500
    Gridsales.Height = Gridsales.Rows * 500
    GridDom.Height = GridDom.Rows * 500
    GridOA.Top = 0
    Gridsales.Top = 0
    GridOA.Left = CmdOABook.Width + 250
    GridOA.ColWidth(0) = 0
    GridDom.Left = GridOA.Width + CmdOABook.Width + 800
    Gridsales.Height = Gridsales.Rows * 450
    Gridsales.FixedRows = 1
    GridOA.Gridlines = flexGridFlat
    Gridsales.Gridlines = flexGridFlat
    GridOAProd.Visible = False
    Gridsales.Left = GridDom.Width + GridOA.Width + CmdOABook.Width + 1500
    'GridSales.Rows = GridSales.Rows - 1
    'GridDom.Rows = GridDom.Rows - 1
    For m = 0 To Gridsales.Cols - 1
            Gridsales.Col = m
            Gridsales.Row = 0
            Gridsales.CellBackColor = vbWhite
    Next
    Gridsales.Visible = True
    Gridsales.Width = Gridsales.Cols * 1500
    GridDom.Width = Gridsales.Width
    GridOA.Width = Gridsales.Width
    GridOA.Rows = Gridsales.Rows
    GridDom.Rows = Gridsales.Rows
    GridOA.Height = Gridsales.Height
    GridDom.Height = Gridsales.Height
    Gridsales.ScrollBars = flexScrollBarBoth
    
    'getwidth
    'GridSales.Left = GridOA.Left
    GetFittingPendingPO
End Sub

Private Sub Command5_Click()
    GridFittings.Visible = False: GridHR.Visible = False:
    Grid.Visible = False: GridPO.Visible = False: GridOA.Visible = False: GridOAProd.Visible = False
    GridDom.Visible = False: Gridsales.Visible = False
    
    GridFittings.Clear: GridHR.Clear: Grid.Clear:            GridPO.Clear: GridOA.Clear: GridOAProd.Clear: GridDom.Clear:     Gridsales.Clear
    
    frmmain.StatusBar1.Panels(1).text = "TRANSIST Report"
    Dim mRs As New ADODB.Recordset, mOatype As String
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Grid.Visible = True
    mStr = " Select P.Srl as [Sr. No.],Convert(varchar(10),P.Docdate,103) as Date,M.Name as [Party Name]," _
            & " P.Billnumber as [Party Inv No.],Convert(varchar(10),P.Billdate,103) as [Party Inv. Date], " _
            & " Sum(S.Qty) as [Trans Qty],Round(Cast(SUM(S.Qty*S.Rate) as Money),2) as [Trans Amt],F139 as [ETD],F140 as [ETA],Cast(Right(P.YEarCode,2) as varchar)+'-'+ cast((Right(P.YearCode,2)+1) as varchar)+'/'+ cast(AddonIc.F138 as varchar) as [REF.],F142 as [Payment Terms],F154 as [Bank Payment Date],Case When Isnull(U.GRNNo,'')<>'' Then 'Done' ELse 'Pending' End as PaymentStatus " _
            & " From Purchase P Inner Join Stock S ON P.Branch = S.Branch And P.YearCode = S.YearCode and " _
            & " P.Type = s.Type And P.Prefix = s.Prefix And P.srl = s.srl " _
            & " Inner Join AddonIC  ON P.Branch = AddonIC.Branch And P.YearCode = AddonIC.YearCode and " _
            & " P.Type = AddonIC.Type And P.Prefix = AddonIC.Prefix And P.srl = AddonIC.srl " _
            & " Inner Join master m ON P.code  = M.Code " _
            & "  Inner Join doctypes on Doctypes.Code = P.Type And Doctypes.branch = P.Branch " _
            & " Left Join UnGRNPayment U On p.Branch =u.Branch and p.Type=u.GRNType and p.Srl = U.GRNNo and p.Docdate = u.grndate " _
            & " Where P.Branch ='HO' And P.SUbtype ='IC' And P.docdate>='01-Apr-2021'  " _
            & "  And Left(P.Authorise,1) ='N' And Doctypes.Code  in ('GSM') Group BY p.yearcode,P.type,P.Srl,P.Billnumber,P.Billdate,M.Name,F139,F140,P.DocDate,F138,F142,u.grnno,F154 " _
            & " Union All Select 'TOTAL ' as [Sr. No.],'' as Date,'' as [Party Name]," _
            & " '' as [Party Inv No.],'' as [Party Inv. Date], " _
            & " Sum(S.Qty) as [Trans Qty],Round(Cast(SUM(S.Qty*S.Rate) as Money),2) as [Trans Amt],'' as [ETD],'' as [ETA],'','','','' " _
            & " From Purchase P Inner Join Stock S ON P.Branch = S.Branch And P.YearCode = S.YearCode and " _
            & " P.Type = s.Type And P.Prefix = s.Prefix And P.srl = s.srl " _
            & " Inner Join AddonIC  ON P.Branch = AddonIC.Branch And P.YearCode = AddonIC.YearCode and " _
            & " P.Type = AddonIC.Type And P.Prefix = AddonIC.Prefix And P.srl = AddonIC.srl " _
            & " Inner Join master m ON P.code  = M.Code " _
            & "  Inner Join doctypes on Doctypes.Code = P.Type And Doctypes.branch = P.Branch " _
            & " Left Join UnGRNPayment U On p.Branch =u.Branch and p.Type=u.GRNType and p.Srl = U.GRNNo and p.Docdate = u.grndate " _
            & " Where P.Branch ='HO' And P.SUbtype ='IC' And P.docdate>='01-Apr-2021'  " _
            & "  And Left(P.Authorise,1) ='N' And Doctypes.Code  in ('GSM')"
             
            
      mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
      If mRs.EOF <> True Then
            Set Grid.DataSource = mRs
      End If
      mRs.Close
      
      Dim Y As Integer, x As Integer
      Y = Grid.Rows - 1
      
      For x = 1 To Grid.Cols - 1
            Grid.Row = Y
            Grid.Col = x
            Grid.CellBackColor = &HC0FFC0
            Grid.CellFontBold = True
      Next
      For x = 1 To Grid.Cols - 1
            Grid.Row = 0
            Grid.Col = x
            Grid.CellBackColor = &HC0FFC0
            Grid.CellFontBold = True
      Next
      For Y = 1 To Grid.Rows - 2
      For x = 1 To Grid.Cols - 1
            Grid.Row = Y
            Grid.Col = x
            Grid.CellBackColor = vbWhite
            Grid.CellFontBold = False
      Next
      Next
      Grid.Top = 100
      Grid.Width = Grid.Cols * 2000
      Grid.Left = CmdOABook.Width + 500
      Grid.Height = Grid.Rows * 500
      Grid.ColWidth(0) = 0: Grid.ColWidth(1) = 1000
      Grid.ColWidth(2) = 1200: Grid.ColWidth(3) = 4500
      Grid.ColWidth(4) = 1500: Grid.ColWidth(5) = 1200
      Grid.ColWidth(6) = 1200: Grid.ColWidth(7) = 1500
      Grid.ColWidth(8) = 1200: Grid.ColWidth(9) = 1200
      Grid.ColWidth(10) = 1200: Grid.ColWidth(11) = 1500: Grid.ColWidth(12) = 1500
      Grid.Height = FrmDashBoard.Height - 800
      
      Grid.ScrollBars = flexScrollBarBoth
      Grid.Width = Screen.Width - (CmdOABook.Width + 800)
End Sub

Private Sub CmdMonthlyOABookExp_Click()
    GridPO.Visible = False: GridFittings.Visible = False: GridHR.Visible = False:
    frmmain.StatusBar1.Panels(1).text = "ORDER BOOKING (MONTHLY)"
    GridDom.Visible = False
    Dim mRs As New ADODB.Recordset, mOatype As String
    Dim mYearCode As String
    mYearCode = GetYearCode(Now):      Gridsales.Clear:     GridOA.Clear: GridOA.Visible = False: Grid.Visible = False: GridOAProd.Clear
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    
    mStr = " Select 'Total' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And  cancflag = 0  And Subtype = 'OS'      And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    Gridsales.Cols = 28:     Gridsales.Rows = 4:    Gridsales.FixedRows = 3:     Gridsales.Col = 0
    Gridsales.Row = 0:    Gridsales.CellFontBold = True:    Gridsales.CellFontSize = 11:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontName = "Tahoma":    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600:    Gridsales.RowHeight(0) = 450: Gridsales.GridLinesFixed = flexGridDots: Gridsales.Width = frmmain.Width - 600
    Dim i As Integer
    For i = 1 To 3
        Gridsales.Col = i:        Gridsales.Row = 1:        Gridsales.CellAlignment = flexAlignCenterTop: Gridsales.CellFontBold = True:   Gridsales.CellFontSize = 9
    Next
    Dim z As Integer
    z = 1
    For z = 1 To 27
        Gridsales.TextMatrix(1, z) = "CURRENT YEAR"
    Next
    Gridsales.Col = 2:    Gridsales.Row = 1:     Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(1) = True:    Gridsales.TextMatrix(2, 2) = "Total"
    Gridsales.TextMatrix(2, 3) = "Total":    Gridsales.Col = 2:      Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True:    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(2) = True
    Gridsales.TextMatrix(3, 2) = "Qty":     Gridsales.TextMatrix(3, 3) = "Value"
    Gridsales.TextMatrix(2, 4) = "April":    Gridsales.TextMatrix(2, 5) = "April":    Gridsales.Col = 4
    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack: Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree:    Gridsales.MergeRow(2) = True:
    Gridsales.TextMatrix(3, 4) = "Qty":      Gridsales.TextMatrix(3, 5) = "Value":    Gridsales.TextMatrix(2, 6) = "May"
    Gridsales.TextMatrix(2, 7) = "May": Gridsales.Col = 6:    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 8) = "June":    Gridsales.TextMatrix(2, 9) = "June":     Gridsales.Col = 8:      Gridsales.Row = 2:     Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True:    Gridsales.TextMatrix(2, 10) = "July":    Gridsales.TextMatrix(2, 11) = "July": Gridsales.Col = 10
    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True:     Gridsales.TextMatrix(2, 12) = "August"
    Gridsales.TextMatrix(2, 13) = "August": Gridsales.Col = 12:   Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True:      Gridsales.TextMatrix(2, 14) = "September":     Gridsales.TextMatrix(2, 15) = "September"
    Gridsales.Col = 14:    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True:    Gridsales.TextMatrix(2, 16) = "October":    Gridsales.TextMatrix(2, 17) = "October"
    Gridsales.Col = 16:     Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True: Gridsales.TextMatrix(2, 18) = "November": Gridsales.TextMatrix(2, 19) = "November"
    Gridsales.Col = 18:     Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True: Gridsales.TextMatrix(2, 20) = "December":   Gridsales.TextMatrix(2, 21) = "December"
    Gridsales.Col = 20:     Gridsales.Row = 2:     Gridsales.CellForeColor = vbBlack:     Gridsales.CellFontBold = True:    Gridsales.TextMatrix(2, 22) = "January":    Gridsales.TextMatrix(2, 23) = "January"
    Gridsales.Col = 22:     Gridsales.Row = 2:     Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True:    Gridsales.TextMatrix(2, 24) = "February":    Gridsales.TextMatrix(2, 25) = "February"
    Gridsales.Col = 24:    Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True:   Gridsales.TextMatrix(2, 26) = "March": Gridsales.TextMatrix(2, 27) = "March"
    Gridsales.Col = 26:     Gridsales.Row = 2:    Gridsales.CellForeColor = vbBlack:    Gridsales.CellFontBold = True
    
    Gridsales.TextMatrix(3, 6) = "Qty":    Gridsales.TextMatrix(3, 7) = "Value": Gridsales.TextMatrix(3, 8) = "Qty":    Gridsales.TextMatrix(3, 9) = "Value"
    Gridsales.TextMatrix(3, 10) = "Qty":    Gridsales.TextMatrix(3, 11) = "Value":    Gridsales.TextMatrix(3, 12) = "Qty":    Gridsales.TextMatrix(3, 13) = "Value"
    Gridsales.TextMatrix(3, 14) = "Qty":    Gridsales.TextMatrix(3, 15) = "Value":    Gridsales.TextMatrix(3, 16) = "Qty":    Gridsales.TextMatrix(3, 17) = "Value"
    Gridsales.TextMatrix(3, 18) = "Qty":    Gridsales.TextMatrix(3, 19) = "Value":    Gridsales.TextMatrix(3, 20) = "Qty":    Gridsales.TextMatrix(3, 21) = "Value"
    Gridsales.TextMatrix(3, 22) = "Qty":    Gridsales.TextMatrix(3, 23) = "Value":    Gridsales.TextMatrix(3, 24) = "Qty":    Gridsales.TextMatrix(3, 25) = "Value"
    Gridsales.TextMatrix(3, 26) = "Qty":    Gridsales.TextMatrix(3, 27) = "Value"
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 2
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellBackColor = &HFFFFC0
    Next
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 3
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellBackColor = &HFFFFC0
    Next
    Gridsales.Rows = Gridsales.Rows + 1
    'GridSales.BorderStyle = flexBorderSingle
    Gridsales.Col = 0: Gridsales.Row = 3:    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10:    Gridsales.CellForeColor = vbBlack:    Gridsales.FixedRows = 2
    Gridsales.GridLinesFixed = flexGridNone:    Gridsales.Rows = 6
    For z = 1 To 27
        Gridsales.TextMatrix(4, z) = "EXPORT"
    Next
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(4) = True
    For n = 1 To Gridsales.Cols - 1
        Gridsales.Row = 4
        Gridsales.Col = n
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellFontBold = True
        Gridsales.CellBackColor = vbGreen
        Gridsales.CellAlignment = flexAlignCenterTop
    Next
    Gridsales.Rows = 6
    i = 5
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.Col = 1
            Gridsales.Row = i
            Gridsales.CellFontBold = True
            Gridsales.CellBackColor = &HC0C0C0
           For n = 2 To Gridsales.Cols - 1
                Gridsales.TextMatrix(i, n) = IIf(IsNull(mRs.Fields(n - 1)) = True, 0, mRs.Fields(n - 1))
                Gridsales.Col = n
                Gridsales.Row = i
                Gridsales.CellFontBold = True
                Gridsales.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
     mStr = " Select Code ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And  Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And  cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) And Code not in (Select code from itemmaster where grp in ( '100573')) group By Code"
    Gridsales.Rows = Gridsales.Rows + 4
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
        If mRs.Fields(0) = "SSPS" Then
            Gridsales.TextMatrix(i, 1) = "SSPS"
            Gridsales.TextMatrix(i, 2) = Val(Gridsales.TextMatrix(i, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i, 3) = Val(Gridsales.TextMatrix(i, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i, 4) = Val(Gridsales.TextMatrix(i, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i, 5) = Val(Gridsales.TextMatrix(i, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i, 6) = Val(Gridsales.TextMatrix(i, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i, 7) = Val(Gridsales.TextMatrix(i, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i, 8) = Val(Gridsales.TextMatrix(i, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i, 9) = Val(Gridsales.TextMatrix(i, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i, 10) = Val(Gridsales.TextMatrix(i, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i, 11) = Val(Gridsales.TextMatrix(i, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i, 12) = Val(Gridsales.TextMatrix(i, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i, 13) = Val(Gridsales.TextMatrix(i, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i, 14) = Val(Gridsales.TextMatrix(i, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i, 15) = Val(Gridsales.TextMatrix(i, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i, 16) = Val(Gridsales.TextMatrix(i, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i, 17) = Val(Gridsales.TextMatrix(i, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i, 18) = Val(Gridsales.TextMatrix(i, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i, 19) = Val(Gridsales.TextMatrix(i, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i, 20) = Val(Gridsales.TextMatrix(i, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i, 21) = Val(Gridsales.TextMatrix(i, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i, 22) = Val(Gridsales.TextMatrix(i, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i, 23) = Val(Gridsales.TextMatrix(i, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i, 24) = Val(Gridsales.TextMatrix(i, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i, 25) = Val(Gridsales.TextMatrix(i, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i, 26) = Val(Gridsales.TextMatrix(i, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i, 27) = Val(Gridsales.TextMatrix(i, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
            Gridsales.TextMatrix(i + 1, 1) = "SSTS & SSUS"
            Gridsales.TextMatrix(i + 1, 2) = Val(Gridsales.TextMatrix(i + 1, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 1, 3) = Val(Gridsales.TextMatrix(i + 1, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 1, 4) = Val(Gridsales.TextMatrix(i + 1, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 1, 5) = Val(Gridsales.TextMatrix(i + 1, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 1, 6) = Val(Gridsales.TextMatrix(i + 1, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 1, 7) = Val(Gridsales.TextMatrix(i + 1, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 1, 8) = Val(Gridsales.TextMatrix(i + 1, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 1, 9) = Val(Gridsales.TextMatrix(i + 1, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 1, 10) = Val(Gridsales.TextMatrix(i + 1, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 1, 11) = Val(Gridsales.TextMatrix(i + 1, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 1, 12) = Val(Gridsales.TextMatrix(i + 1, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 1, 13) = Val(Gridsales.TextMatrix(i + 1, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 1, 14) = Val(Gridsales.TextMatrix(i + 1, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 1, 15) = Val(Gridsales.TextMatrix(i + 1, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 1, 16) = Val(Gridsales.TextMatrix(i + 1, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 1, 17) = Val(Gridsales.TextMatrix(i + 1, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 1, 18) = Val(Gridsales.TextMatrix(i + 1, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 1, 19) = Val(Gridsales.TextMatrix(i + 1, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 1, 20) = Val(Gridsales.TextMatrix(i + 1, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 1, 21) = Val(Gridsales.TextMatrix(i + 1, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 1, 22) = Val(Gridsales.TextMatrix(i + 1, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 1, 23) = Val(Gridsales.TextMatrix(i + 1, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 1, 24) = Val(Gridsales.TextMatrix(i + 1, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 1, 25) = Val(Gridsales.TextMatrix(i + 1, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 1, 26) = Val(Gridsales.TextMatrix(i + 1, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 1, 27) = Val(Gridsales.TextMatrix(i + 1, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSBS" Then
            Gridsales.TextMatrix(i + 2, 1) = "SSBS"
            Gridsales.TextMatrix(i + 2, 2) = Val(Gridsales.TextMatrix(i + 2, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 2, 3) = Val(Gridsales.TextMatrix(i + 2, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 2, 4) = Val(Gridsales.TextMatrix(i + 2, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 2, 5) = Val(Gridsales.TextMatrix(i + 2, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 2, 6) = Val(Gridsales.TextMatrix(i + 2, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 2, 7) = Val(Gridsales.TextMatrix(i + 2, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 2, 8) = Val(Gridsales.TextMatrix(i + 2, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 2, 9) = Val(Gridsales.TextMatrix(i + 2, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 2, 10) = Val(Gridsales.TextMatrix(i + 2, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 2, 11) = Val(Gridsales.TextMatrix(i + 2, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 2, 12) = Val(Gridsales.TextMatrix(i + 2, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 2, 13) = Val(Gridsales.TextMatrix(i + 2, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 2, 14) = Val(Gridsales.TextMatrix(i + 2, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 2, 15) = Val(Gridsales.TextMatrix(i + 2, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 2, 16) = Val(Gridsales.TextMatrix(i + 2, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 2, 17) = Val(Gridsales.TextMatrix(i + 2, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 2, 18) = Val(Gridsales.TextMatrix(i + 2, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 2, 19) = Val(Gridsales.TextMatrix(i + 2, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 2, 20) = Val(Gridsales.TextMatrix(i + 2, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 2, 21) = Val(Gridsales.TextMatrix(i + 2, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 2, 22) = Val(Gridsales.TextMatrix(i + 2, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 2, 23) = Val(Gridsales.TextMatrix(i + 2, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 2, 24) = Val(Gridsales.TextMatrix(i + 2, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 2, 25) = Val(Gridsales.TextMatrix(i + 2, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 2, 26) = Val(Gridsales.TextMatrix(i + 2, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 2, 27) = Val(Gridsales.TextMatrix(i + 2, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "S.S. ROUND BAR" Or mRs.Fields(0) = "S.S.R.Bar" Then
            Gridsales.TextMatrix(i + 3, 1) = "S.S.R.Bar"
            Gridsales.TextMatrix(i + 3, 2) = Val(Gridsales.TextMatrix(i + 3, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 3, 3) = Val(Gridsales.TextMatrix(i + 3, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 3, 4) = Val(Gridsales.TextMatrix(i + 3, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 3, 5) = Val(Gridsales.TextMatrix(i + 3, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 3, 6) = Val(Gridsales.TextMatrix(i + 3, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 3, 7) = Val(Gridsales.TextMatrix(i + 3, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 3, 8) = Val(Gridsales.TextMatrix(i + 3, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 3, 9) = Val(Gridsales.TextMatrix(i + 3, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 3, 10) = Val(Gridsales.TextMatrix(i + 3, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 3, 11) = Val(Gridsales.TextMatrix(i + 3, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 3, 12) = Val(Gridsales.TextMatrix(i + 3, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 3, 13) = Val(Gridsales.TextMatrix(i + 3, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 3, 14) = Val(Gridsales.TextMatrix(i + 3, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 3, 15) = Val(Gridsales.TextMatrix(i + 3, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 3, 16) = Val(Gridsales.TextMatrix(i + 3, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 3, 17) = Val(Gridsales.TextMatrix(i + 3, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 3, 18) = Val(Gridsales.TextMatrix(i + 3, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 3, 19) = Val(Gridsales.TextMatrix(i + 3, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 3, 20) = Val(Gridsales.TextMatrix(i + 3, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 3, 21) = Val(Gridsales.TextMatrix(i + 3, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 3, 22) = Val(Gridsales.TextMatrix(i + 3, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 3, 23) = Val(Gridsales.TextMatrix(i + 3, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 3, 24) = Val(Gridsales.TextMatrix(i + 3, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 3, 25) = Val(Gridsales.TextMatrix(i + 3, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 3, 26) = Val(Gridsales.TextMatrix(i + 3, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 3, 27) = Val(Gridsales.TextMatrix(i + 3, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSEST" Then
            Gridsales.TextMatrix(i + 4, 1) = "SSESP & SSEST"
            Gridsales.TextMatrix(i + 4, 2) = Val(Gridsales.TextMatrix(i + 4, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 4, 3) = Val(Gridsales.TextMatrix(i + 4, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 4, 4) = Val(Gridsales.TextMatrix(i + 4, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 4, 5) = Val(Gridsales.TextMatrix(i + 4, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 4, 6) = Val(Gridsales.TextMatrix(i + 4, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 4, 7) = Val(Gridsales.TextMatrix(i + 4, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 4, 8) = Val(Gridsales.TextMatrix(i + 4, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 4, 9) = Val(Gridsales.TextMatrix(i + 4, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 4, 10) = Val(Gridsales.TextMatrix(i + 4, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 4, 11) = Val(Gridsales.TextMatrix(i + 4, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 4, 12) = Val(Gridsales.TextMatrix(i + 4, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 4, 13) = Val(Gridsales.TextMatrix(i + 4, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 4, 14) = Val(Gridsales.TextMatrix(i + 4, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 4, 15) = Val(Gridsales.TextMatrix(i + 4, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 4, 16) = Val(Gridsales.TextMatrix(i + 4, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 4, 17) = Val(Gridsales.TextMatrix(i + 4, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 4, 18) = Val(Gridsales.TextMatrix(i + 4, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 4, 19) = Val(Gridsales.TextMatrix(i + 4, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 4, 20) = Val(Gridsales.TextMatrix(i + 4, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 4, 21) = Val(Gridsales.TextMatrix(i + 4, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 4, 22) = Val(Gridsales.TextMatrix(i + 4, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 4, 23) = Val(Gridsales.TextMatrix(i + 4, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 4, 24) = Val(Gridsales.TextMatrix(i + 4, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 4, 25) = Val(Gridsales.TextMatrix(i + 4, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 4, 26) = Val(Gridsales.TextMatrix(i + 4, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 4, 27) = Val(Gridsales.TextMatrix(i + 4, 27)) + mRs.Fields(26)
         End If
         ''SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST'
          mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    Gridsales.TextMatrix(i + 4, 1) = "SSESP & SSEST"
            
    i = i + 5
    Gridsales.Rows = Gridsales.Rows + 1
   ' i = i + 1
    'Fittings
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsExp.inf")
     mStr = " Select 'Fittings' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And  Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And  cancflag = 0  And Subtype = 'OS'    And Type in (" + mOatype + ") And Code in (Select code from itemmaster where grp in ( '100573'))"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Gridsales.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Gridsales.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Gridsales.TextMatrix(i, 8) = IIf(IsNull(mRs.Fields(7)) = True, 0, mRs.Fields(7))
            Gridsales.TextMatrix(i, 9) = IIf(IsNull(mRs.Fields(8)) = True, 0, mRs.Fields(8))
            Gridsales.TextMatrix(i, 10) = IIf(IsNull(mRs.Fields(9)) = True, 0, mRs.Fields(9))
            Gridsales.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, 0, mRs.Fields(10))
            Gridsales.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, 0, mRs.Fields(11))
            Gridsales.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, 0, mRs.Fields(12))
            Gridsales.TextMatrix(i, 14) = IIf(IsNull(mRs.Fields(13)) = True, 0, mRs.Fields(13))
            Gridsales.TextMatrix(i, 15) = IIf(IsNull(mRs.Fields(14)) = True, 0, mRs.Fields(14))
            Gridsales.TextMatrix(i, 16) = IIf(IsNull(mRs.Fields(15)) = True, 0, mRs.Fields(15))
            Gridsales.TextMatrix(i, 17) = IIf(IsNull(mRs.Fields(16)) = True, 0, mRs.Fields(16))
            Gridsales.TextMatrix(i, 18) = IIf(IsNull(mRs.Fields(17)) = True, 0, mRs.Fields(17))
            Gridsales.TextMatrix(i, 19) = IIf(IsNull(mRs.Fields(18)) = True, 0, mRs.Fields(18))
            Gridsales.TextMatrix(i, 20) = IIf(IsNull(mRs.Fields(19)) = True, 0, mRs.Fields(19))
            Gridsales.TextMatrix(i, 21) = IIf(IsNull(mRs.Fields(20)) = True, 0, mRs.Fields(20))
            Gridsales.TextMatrix(i, 22) = IIf(IsNull(mRs.Fields(21)) = True, 0, mRs.Fields(21))
            Gridsales.TextMatrix(i, 23) = IIf(IsNull(mRs.Fields(22)) = True, 0, mRs.Fields(22))
            Gridsales.TextMatrix(i, 24) = IIf(IsNull(mRs.Fields(23)) = True, 0, mRs.Fields(23))
            Gridsales.TextMatrix(i, 25) = IIf(IsNull(mRs.Fields(24)) = True, 0, mRs.Fields(24))
            Gridsales.TextMatrix(i, 26) = IIf(IsNull(mRs.Fields(25)) = True, 0, mRs.Fields(25))
            Gridsales.TextMatrix(i, 27) = IIf(IsNull(mRs.Fields(26)) = True, 0, mRs.Fields(26))
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
   ' GridSales.Rows = GridSales.Rows - 1
    For i = 1 To Gridsales.Rows - 1
        For n = 1 To Gridsales.Cols - 1
            Gridsales.ColWidth(n) = 1300
            If i > 5 Then
            Gridsales.Row = i
            Gridsales.Col = n
            Gridsales.CellBackColor = vbWhite
            End If
        Next
    Next
    Gridsales.Height = Gridsales.Rows * 450
    Dim Y As Integer
    Gridsales.ColWidth(0) = 0
    'GridSales.Rows = GridSales.Rows - 1
    Gridsales.Left = CmdOABook.Width + 500
    GetMonthlyBookingExp
End Sub

Private Sub Command7_Click()
GridFittings.Visible = False: frmmain.StatusBar1.Panels(1).text = "MONTHLY SALES Export"
GridDom.Visible = False: GridPO.Visible = False
Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim mOatype As String
    mYearCode = GetYearCode(Now)
    Gridsales.Clear
    GridOA.Clear
    GridOA.Visible = False
    Grid.Visible = False
    GridOAProd.Clear
    
      mStr = " Select 'TOTAL' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & "  Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & "  Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & "  Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & "  Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & "  Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & "  Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & "  Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & "  Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & "  Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & "  Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & "  Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & "  Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & "  Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & "  Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & "  Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & "  Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & "  Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & "  Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & "  Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & "  Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'   Then Abs(Amt) Else 0 End),0) as Febamt," _
    & "  Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Maramt from Stock  Where Yearcode = '" + mYearCode + "' And Type in ('EXS') And branch='HO'  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0)"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Gridsales.Cols = 28
    Gridsales.Rows = 4
    Gridsales.FixedRows = 3
    Gridsales.Col = 0
    Gridsales.Row = 0
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 11
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontName = "Tahoma"
    Gridsales.CellFontUnderline = True
    Gridsales.ColWidth(0) = 1600
    Gridsales.RowHeight(0) = 300
    Gridsales.GridLinesFixed = flexGridDots
    
    Gridsales.Width = frmmain.Width - 600
        
    Dim i As Integer
    
    
    For i = 1 To 3
        Gridsales.Col = i
        Gridsales.Row = 1
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 9
    Next
    
    Gridsales.TextMatrix(1, 1) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 2) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 3) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 4) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 5) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 6) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 7) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 8) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 9) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 10) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 11) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 12) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 13) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 14) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 15) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 16) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 17) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 18) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 19) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 20) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 21) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 22) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 23) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 24) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 25) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 26) = "CURRENT YEAR"
    Gridsales.TextMatrix(1, 27) = "CURRENT YEAR"
    Gridsales.Col = 2
    Gridsales.Row = 1
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(1) = True
    
    
    
    Gridsales.TextMatrix(2, 2) = "Total"
    Gridsales.TextMatrix(2, 3) = "Total"
    
    Gridsales.Col = 2
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(2) = True
    
    Gridsales.TextMatrix(3, 2) = "Qty"
    Gridsales.TextMatrix(3, 3) = "Value"
    
    
    Gridsales.TextMatrix(2, 4) = "April"
    Gridsales.TextMatrix(2, 5) = "April"
    
    Gridsales.Col = 4
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(2) = True
    
    Gridsales.TextMatrix(3, 4) = "Qty"
    Gridsales.TextMatrix(3, 5) = "Value"
    
    
    Gridsales.TextMatrix(2, 6) = "May"
    Gridsales.TextMatrix(2, 7) = "May"
    
    Gridsales.Col = 6
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 8) = "June"
    Gridsales.TextMatrix(2, 9) = "June"
    
    Gridsales.Col = 8
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 10) = "July"
    Gridsales.TextMatrix(2, 11) = "July"
    
    Gridsales.Col = 10
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 12) = "August"
    Gridsales.TextMatrix(2, 13) = "August"
    
    Gridsales.Col = 12
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 14) = "September"
    Gridsales.TextMatrix(2, 15) = "September"
    
    Gridsales.Col = 14
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 16) = "October"
    Gridsales.TextMatrix(2, 17) = "October"
    
    Gridsales.Col = 16
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 18) = "November"
    Gridsales.TextMatrix(2, 19) = "November"
    
    Gridsales.Col = 18
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 20) = "December"
    Gridsales.TextMatrix(2, 21) = "December"
    
    Gridsales.Col = 20
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 22) = "January"
    Gridsales.TextMatrix(2, 23) = "January"
    
    Gridsales.Col = 22
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 24) = "February"
    Gridsales.TextMatrix(2, 25) = "February"
    
    Gridsales.Col = 24
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    Gridsales.TextMatrix(2, 26) = "March"
    Gridsales.TextMatrix(2, 27) = "March"
    
    Gridsales.Col = 26
    Gridsales.Row = 2
    Gridsales.CellForeColor = vbBlack
    Gridsales.CellFontBold = True
    
    
    Gridsales.TextMatrix(3, 6) = "Qty"
    Gridsales.TextMatrix(3, 7) = "Value"
    Gridsales.TextMatrix(3, 8) = "Qty"
    Gridsales.TextMatrix(3, 9) = "Value"
    Gridsales.TextMatrix(3, 10) = "Qty"
    Gridsales.TextMatrix(3, 11) = "Value"
    Gridsales.TextMatrix(3, 12) = "Qty"
    Gridsales.TextMatrix(3, 13) = "Value"
    Gridsales.TextMatrix(3, 14) = "Qty"
    Gridsales.TextMatrix(3, 15) = "Value"
    Gridsales.TextMatrix(3, 16) = "Qty"
    Gridsales.TextMatrix(3, 17) = "Value"
    Gridsales.TextMatrix(3, 18) = "Qty"
    Gridsales.TextMatrix(3, 19) = "Value"
    Gridsales.TextMatrix(3, 20) = "Qty"
    Gridsales.TextMatrix(3, 21) = "Value"
    Gridsales.TextMatrix(3, 22) = "Qty"
    Gridsales.TextMatrix(3, 23) = "Value"
    Gridsales.TextMatrix(3, 24) = "Qty"
    Gridsales.TextMatrix(3, 25) = "Value"
    Gridsales.TextMatrix(3, 26) = "Qty"
    Gridsales.TextMatrix(3, 27) = "Value"
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 2
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellBackColor = &HFFFFC0
    Next
    
    
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.Col = i
        Gridsales.Row = 3
        Gridsales.CellAlignment = flexAlignCenterTop
        Gridsales.CellFontBold = True
        Gridsales.CellFontSize = 8
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellBackColor = &HFFFFC0
    Next
    
    Gridsales.Rows = Gridsales.Rows + 1
    'GridSales.BorderStyle = flexBorderSingle
    
    Gridsales.Col = 0
    Gridsales.Row = 3
    Gridsales.CellFontBold = True
    Gridsales.CellFontSize = 10
    Gridsales.CellForeColor = vbBlack
   
    Gridsales.FixedRows = 2
    Gridsales.GridLinesFixed = flexGridNone
     
    Gridsales.Rows = 6
    Gridsales.TextMatrix(4, 1) = "EXPORT"
    Gridsales.TextMatrix(4, 2) = "EXPORT"
    Gridsales.TextMatrix(4, 3) = "EXPORT"
    Gridsales.TextMatrix(4, 4) = "EXPORT"
    Gridsales.TextMatrix(4, 5) = "EXPORT"
    Gridsales.TextMatrix(4, 6) = "EXPORT"
    Gridsales.TextMatrix(4, 7) = "EXPORT"
    Gridsales.TextMatrix(4, 8) = "EXPORT"
    Gridsales.TextMatrix(4, 9) = "EXPORT"
    Gridsales.TextMatrix(4, 10) = "EXPORT"
    Gridsales.TextMatrix(4, 11) = "EXPORT"
    Gridsales.TextMatrix(4, 12) = "EXPORT"
    Gridsales.TextMatrix(4, 13) = "EXPORT"
    Gridsales.TextMatrix(4, 14) = "EXPORT"
    Gridsales.TextMatrix(4, 15) = "EXPORT"
    Gridsales.TextMatrix(4, 16) = "EXPORT"
    Gridsales.TextMatrix(4, 17) = "EXPORT"
    Gridsales.TextMatrix(4, 18) = "EXPORT"
    Gridsales.TextMatrix(4, 19) = "EXPORT"
    Gridsales.TextMatrix(4, 20) = "EXPORT"
    Gridsales.TextMatrix(4, 21) = "EXPORT"
    Gridsales.TextMatrix(4, 22) = "EXPORT"
    Gridsales.TextMatrix(4, 23) = "EXPORT"
    Gridsales.TextMatrix(4, 24) = "EXPORT"
    Gridsales.TextMatrix(4, 25) = "EXPORT"
    Gridsales.TextMatrix(4, 26) = "EXPORT"
    Gridsales.TextMatrix(4, 27) = "EXPORT"
    Gridsales.MergeCells = flexMergeFree
    Gridsales.MergeRow(4) = True
    
    For n = 1 To Gridsales.Cols - 1
        Gridsales.Row = 4
        Gridsales.Col = n
        Gridsales.CellForeColor = vbBlack
        Gridsales.CellFontBold = True
        Gridsales.CellBackColor = vbGreen
        Gridsales.CellAlignment = flexAlignCenterTop
    Next
    
    
    
    Gridsales.Rows = 6
    i = 5
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = "Total"
            Gridsales.Col = 1
            Gridsales.Row = i
            Gridsales.CellFontBold = True
                Gridsales.CellBackColor = &HC0C0C0
            
            For n = 2 To Gridsales.Cols - 1
                Gridsales.TextMatrix(i, n) = IIf(IsNull(mRs.Fields(n - 1)) = True, 0, mRs.Fields(n - 1))
                Gridsales.Col = n
                Gridsales.Row = i
                Gridsales.CellFontBold = True
                Gridsales.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    mStr = " Select Code ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Type in ('EXS') And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and branch='HO'   And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0) group By Code Order By Code"
    Gridsales.Rows = Gridsales.Rows + 4
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
         If mRs.Fields(0) = "SSPS" Then
            Gridsales.TextMatrix(i, 1) = "SSPS"
            Gridsales.TextMatrix(i, 2) = Val(Gridsales.TextMatrix(i, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i, 3) = Val(Gridsales.TextMatrix(i, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i, 4) = Val(Gridsales.TextMatrix(i, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i, 5) = Val(Gridsales.TextMatrix(i, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i, 6) = Val(Gridsales.TextMatrix(i, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i, 7) = Val(Gridsales.TextMatrix(i, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i, 8) = Val(Gridsales.TextMatrix(i, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i, 9) = Val(Gridsales.TextMatrix(i, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i, 10) = Val(Gridsales.TextMatrix(i, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i, 11) = Val(Gridsales.TextMatrix(i, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i, 12) = Val(Gridsales.TextMatrix(i, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i, 13) = Val(Gridsales.TextMatrix(i, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i, 14) = Val(Gridsales.TextMatrix(i, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i, 15) = Val(Gridsales.TextMatrix(i, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i, 16) = Val(Gridsales.TextMatrix(i, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i, 17) = Val(Gridsales.TextMatrix(i, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i, 18) = Val(Gridsales.TextMatrix(i, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i, 19) = Val(Gridsales.TextMatrix(i, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i, 20) = Val(Gridsales.TextMatrix(i, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i, 21) = Val(Gridsales.TextMatrix(i, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i, 22) = Val(Gridsales.TextMatrix(i, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i, 23) = Val(Gridsales.TextMatrix(i, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i, 24) = Val(Gridsales.TextMatrix(i, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i, 25) = Val(Gridsales.TextMatrix(i, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i, 26) = Val(Gridsales.TextMatrix(i, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i, 27) = Val(Gridsales.TextMatrix(i, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
            Gridsales.TextMatrix(i + 1, 1) = "SSTS & SSUS"
            Gridsales.TextMatrix(i + 1, 2) = Val(Gridsales.TextMatrix(i + 1, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 1, 3) = Val(Gridsales.TextMatrix(i + 1, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 1, 4) = Val(Gridsales.TextMatrix(i + 1, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 1, 5) = Val(Gridsales.TextMatrix(i + 1, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 1, 6) = Val(Gridsales.TextMatrix(i + 1, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 1, 7) = Val(Gridsales.TextMatrix(i + 1, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 1, 8) = Val(Gridsales.TextMatrix(i + 1, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 1, 9) = Val(Gridsales.TextMatrix(i + 1, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 1, 10) = Val(Gridsales.TextMatrix(i + 1, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 1, 11) = Val(Gridsales.TextMatrix(i + 1, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 1, 12) = Val(Gridsales.TextMatrix(i + 1, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 1, 13) = Val(Gridsales.TextMatrix(i + 1, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 1, 14) = Val(Gridsales.TextMatrix(i + 1, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 1, 15) = Val(Gridsales.TextMatrix(i + 1, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 1, 16) = Val(Gridsales.TextMatrix(i + 1, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 1, 17) = Val(Gridsales.TextMatrix(i + 1, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 1, 18) = Val(Gridsales.TextMatrix(i + 1, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 1, 19) = Val(Gridsales.TextMatrix(i + 1, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 1, 20) = Val(Gridsales.TextMatrix(i + 1, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 1, 21) = Val(Gridsales.TextMatrix(i + 1, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 1, 22) = Val(Gridsales.TextMatrix(i + 1, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 1, 23) = Val(Gridsales.TextMatrix(i + 1, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 1, 24) = Val(Gridsales.TextMatrix(i + 1, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 1, 25) = Val(Gridsales.TextMatrix(i + 1, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 1, 26) = Val(Gridsales.TextMatrix(i + 1, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 1, 27) = Val(Gridsales.TextMatrix(i + 1, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSBS" Then
            Gridsales.TextMatrix(i + 2, 1) = "SSBS"
            Gridsales.TextMatrix(i + 2, 2) = Val(Gridsales.TextMatrix(i + 2, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 2, 3) = Val(Gridsales.TextMatrix(i + 2, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 2, 4) = Val(Gridsales.TextMatrix(i + 2, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 2, 5) = Val(Gridsales.TextMatrix(i + 2, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 2, 6) = Val(Gridsales.TextMatrix(i + 2, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 2, 7) = Val(Gridsales.TextMatrix(i + 2, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 2, 8) = Val(Gridsales.TextMatrix(i + 2, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 2, 9) = Val(Gridsales.TextMatrix(i + 2, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 2, 10) = Val(Gridsales.TextMatrix(i + 2, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 2, 11) = Val(Gridsales.TextMatrix(i + 2, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 2, 12) = Val(Gridsales.TextMatrix(i + 2, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 2, 13) = Val(Gridsales.TextMatrix(i + 2, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 2, 14) = Val(Gridsales.TextMatrix(i + 2, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 2, 15) = Val(Gridsales.TextMatrix(i + 2, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 2, 16) = Val(Gridsales.TextMatrix(i + 2, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 2, 17) = Val(Gridsales.TextMatrix(i + 2, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 2, 18) = Val(Gridsales.TextMatrix(i + 2, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 2, 19) = Val(Gridsales.TextMatrix(i + 2, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 2, 20) = Val(Gridsales.TextMatrix(i + 2, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 2, 21) = Val(Gridsales.TextMatrix(i + 2, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 2, 22) = Val(Gridsales.TextMatrix(i + 2, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 2, 23) = Val(Gridsales.TextMatrix(i + 2, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 2, 24) = Val(Gridsales.TextMatrix(i + 2, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 2, 25) = Val(Gridsales.TextMatrix(i + 2, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 2, 26) = Val(Gridsales.TextMatrix(i + 2, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 2, 27) = Val(Gridsales.TextMatrix(i + 2, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "S.S. ROUND BAR" Or mRs.Fields(0) = "S.S.R.Bar" Then
            Gridsales.TextMatrix(i + 3, 1) = "S.S.R.Bar"
            Gridsales.TextMatrix(i + 3, 2) = Val(Gridsales.TextMatrix(i + 3, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 3, 3) = Val(Gridsales.TextMatrix(i + 3, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 3, 4) = Val(Gridsales.TextMatrix(i + 3, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 3, 5) = Val(Gridsales.TextMatrix(i + 3, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 3, 6) = Val(Gridsales.TextMatrix(i + 3, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 3, 7) = Val(Gridsales.TextMatrix(i + 3, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 3, 8) = Val(Gridsales.TextMatrix(i + 3, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 3, 9) = Val(Gridsales.TextMatrix(i + 3, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 3, 10) = Val(Gridsales.TextMatrix(i + 3, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 3, 11) = Val(Gridsales.TextMatrix(i + 3, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 3, 12) = Val(Gridsales.TextMatrix(i + 3, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 3, 13) = Val(Gridsales.TextMatrix(i + 3, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 3, 14) = Val(Gridsales.TextMatrix(i + 3, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 3, 15) = Val(Gridsales.TextMatrix(i + 3, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 3, 16) = Val(Gridsales.TextMatrix(i + 3, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 3, 17) = Val(Gridsales.TextMatrix(i + 3, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 3, 18) = Val(Gridsales.TextMatrix(i + 3, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 3, 19) = Val(Gridsales.TextMatrix(i + 3, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 3, 20) = Val(Gridsales.TextMatrix(i + 3, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 3, 21) = Val(Gridsales.TextMatrix(i + 3, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 3, 22) = Val(Gridsales.TextMatrix(i + 3, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 3, 23) = Val(Gridsales.TextMatrix(i + 3, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 3, 24) = Val(Gridsales.TextMatrix(i + 3, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 3, 25) = Val(Gridsales.TextMatrix(i + 3, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 3, 26) = Val(Gridsales.TextMatrix(i + 3, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 3, 27) = Val(Gridsales.TextMatrix(i + 3, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSEST" Then
            Gridsales.TextMatrix(i + 4, 1) = "SSESP & SSEST"
            Gridsales.TextMatrix(i + 4, 2) = Val(Gridsales.TextMatrix(i + 4, 2)) + mRs.Fields(1)
            Gridsales.TextMatrix(i + 4, 3) = Val(Gridsales.TextMatrix(i + 4, 3)) + mRs.Fields(2)
            Gridsales.TextMatrix(i + 4, 4) = Val(Gridsales.TextMatrix(i + 4, 4)) + mRs.Fields(3)
            Gridsales.TextMatrix(i + 4, 5) = Val(Gridsales.TextMatrix(i + 4, 5)) + mRs.Fields(4)
            Gridsales.TextMatrix(i + 4, 6) = Val(Gridsales.TextMatrix(i + 4, 6)) + mRs.Fields(5)
            Gridsales.TextMatrix(i + 4, 7) = Val(Gridsales.TextMatrix(i + 4, 7)) + mRs.Fields(6)
            Gridsales.TextMatrix(i + 4, 8) = Val(Gridsales.TextMatrix(i + 4, 8)) + mRs.Fields(7)
            Gridsales.TextMatrix(i + 4, 9) = Val(Gridsales.TextMatrix(i + 4, 9)) + mRs.Fields(8)
            Gridsales.TextMatrix(i + 4, 10) = Val(Gridsales.TextMatrix(i + 4, 10)) + mRs.Fields(9)
            Gridsales.TextMatrix(i + 4, 11) = Val(Gridsales.TextMatrix(i + 4, 11)) + mRs.Fields(10)
            Gridsales.TextMatrix(i + 4, 12) = Val(Gridsales.TextMatrix(i + 4, 12)) + mRs.Fields(11)
            Gridsales.TextMatrix(i + 4, 13) = Val(Gridsales.TextMatrix(i + 4, 13)) + mRs.Fields(12)
            Gridsales.TextMatrix(i + 4, 14) = Val(Gridsales.TextMatrix(i + 4, 14)) + mRs.Fields(13)
            Gridsales.TextMatrix(i + 4, 15) = Val(Gridsales.TextMatrix(i + 4, 15)) + mRs.Fields(14)
            Gridsales.TextMatrix(i + 4, 16) = Val(Gridsales.TextMatrix(i + 4, 16)) + mRs.Fields(15)
            Gridsales.TextMatrix(i + 4, 17) = Val(Gridsales.TextMatrix(i + 4, 17)) + mRs.Fields(16)
            Gridsales.TextMatrix(i + 4, 18) = Val(Gridsales.TextMatrix(i + 4, 18)) + mRs.Fields(17)
            Gridsales.TextMatrix(i + 4, 19) = Val(Gridsales.TextMatrix(i + 4, 19)) + mRs.Fields(18)
            Gridsales.TextMatrix(i + 4, 20) = Val(Gridsales.TextMatrix(i + 4, 20)) + mRs.Fields(19)
            Gridsales.TextMatrix(i + 4, 21) = Val(Gridsales.TextMatrix(i + 4, 21)) + mRs.Fields(20)
            Gridsales.TextMatrix(i + 4, 22) = Val(Gridsales.TextMatrix(i + 4, 22)) + mRs.Fields(21)
            Gridsales.TextMatrix(i + 4, 23) = Val(Gridsales.TextMatrix(i + 4, 23)) + mRs.Fields(22)
            Gridsales.TextMatrix(i + 4, 24) = Val(Gridsales.TextMatrix(i + 4, 24)) + mRs.Fields(23)
            Gridsales.TextMatrix(i + 4, 25) = Val(Gridsales.TextMatrix(i + 4, 25)) + mRs.Fields(24)
            Gridsales.TextMatrix(i + 4, 26) = Val(Gridsales.TextMatrix(i + 4, 26)) + mRs.Fields(25)
            Gridsales.TextMatrix(i + 4, 27) = Val(Gridsales.TextMatrix(i + 4, 27)) + mRs.Fields(26)
         End If
         ''SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar'
           mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    Gridsales.TextMatrix(i + 4, 1) = "SSESP & SSEST"
    i = i + 5
    
    'Sales Fittings
    Gridsales.Rows = Gridsales.Rows + 1
    mStr = " Select 'Fittings' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "' Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Amt) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '" + mYearCode + "' And Type in ('EXS') And Code in (Select Code From Itemmaster i where grp in ('100573')) and branch='HO'   And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Gridsales.TextMatrix(i, 1) = mRs.Fields(0)
            Gridsales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Gridsales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Gridsales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Gridsales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Gridsales.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Gridsales.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Gridsales.TextMatrix(i, 8) = IIf(IsNull(mRs.Fields(7)) = True, 0, mRs.Fields(7))
            Gridsales.TextMatrix(i, 9) = IIf(IsNull(mRs.Fields(8)) = True, 0, mRs.Fields(8))
            Gridsales.TextMatrix(i, 10) = IIf(IsNull(mRs.Fields(9)) = True, 0, mRs.Fields(9))
            Gridsales.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, 0, mRs.Fields(10))
            Gridsales.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, 0, mRs.Fields(11))
            Gridsales.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, 0, mRs.Fields(12))
            Gridsales.TextMatrix(i, 14) = IIf(IsNull(mRs.Fields(13)) = True, 0, mRs.Fields(13))
            Gridsales.TextMatrix(i, 15) = IIf(IsNull(mRs.Fields(14)) = True, 0, mRs.Fields(14))
            Gridsales.TextMatrix(i, 16) = IIf(IsNull(mRs.Fields(15)) = True, 0, mRs.Fields(15))
            Gridsales.TextMatrix(i, 17) = IIf(IsNull(mRs.Fields(16)) = True, 0, mRs.Fields(16))
            Gridsales.TextMatrix(i, 18) = IIf(IsNull(mRs.Fields(17)) = True, 0, mRs.Fields(17))
            Gridsales.TextMatrix(i, 19) = IIf(IsNull(mRs.Fields(18)) = True, 0, mRs.Fields(18))
            Gridsales.TextMatrix(i, 20) = IIf(IsNull(mRs.Fields(19)) = True, 0, mRs.Fields(19))
            Gridsales.TextMatrix(i, 21) = IIf(IsNull(mRs.Fields(20)) = True, 0, mRs.Fields(20))
            Gridsales.TextMatrix(i, 22) = IIf(IsNull(mRs.Fields(21)) = True, 0, mRs.Fields(21))
            Gridsales.TextMatrix(i, 23) = IIf(IsNull(mRs.Fields(22)) = True, 0, mRs.Fields(22))
            Gridsales.TextMatrix(i, 24) = IIf(IsNull(mRs.Fields(23)) = True, 0, mRs.Fields(23))
            Gridsales.TextMatrix(i, 25) = IIf(IsNull(mRs.Fields(24)) = True, 0, mRs.Fields(24))
            Gridsales.TextMatrix(i, 26) = IIf(IsNull(mRs.Fields(25)) = True, 0, mRs.Fields(25))
            Gridsales.TextMatrix(i, 27) = IIf(IsNull(mRs.Fields(26)) = True, 0, mRs.Fields(26))
            
            i = i + 1
            Gridsales.Rows = Gridsales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
   
    For i = 1 To Gridsales.Rows - 1
        For n = 1 To Gridsales.Cols - 1
            Gridsales.ColWidth(n) = 1200
            If i > 5 Then
            Gridsales.Row = i
            Gridsales.Col = n
            Gridsales.CellBackColor = vbWhite
            End If
        Next
    Next
    
    For i = 1 To Gridsales.Cols - 1
        Gridsales.ColWidth(i) = TextWidth(Gridsales.TextMatrix(5, i)) + 500
    Next
    getMonthlySalesExp
End Sub



Private Sub Command8_Click()
GridFittings.Visible = False: frmmain.StatusBar1.Panels(1).text = "Pending OA For WO"
    GridDom.Visible = False: GridPO.Visible = False
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim mOatype As String
    mYearCode = GetYearCode(Now)
    Gridsales.Clear
    GridOA.Clear
    GridOA.Rows = 2
    GridOA.Visible = False
    Grid.Visible = False
    GridOAProd.Clear
    GridOA.Visible = True
    
    Grid.Visible = False
    GridOAProd.Visible = False
    Gridsales.Visible = False
    GridHR.Visible = False
    GridDom.Visible = False
    GridFittings.Visible = False
    
    If FindValue("Select isnull(Name,'') from Sysobjects Where Name ='TMPOAWO'") <> "" Then
        CnnDatabase.Execute "Drop table TMPOAWO"
    End If
    If FindValue("Select isnull(Name,'') from Sysobjects Where Name ='TmpRMPending1'") <> "" Then
        CnnDatabase.Execute "Drop table TmpRMPending1"
    End If
    
    mStr = " Select Ordersstk.Srl,Ordersstk.sno,Ordersstk.Docdate," _
            & " Master.name as party,Ordersstk.Code,itemmaster.name as iname,Ordersstk.pending,Ordersstk.Qty,Ordersstk.Qty2,Ordersstk.Amt,oRDERSSTK.XLENGTH," _
            & " Ordersstk.xOd , Ordersstk.xThk, Ordersstk.XNOI, Ordersstk.XWFI, Ordersstk.XGRADE, Ordersstk.XSPEC, Ordersstk.Rate, Ordersstk.RatePer" _
            & "  into TmpOAWO From Ordersstk inner join orders on ordersstk.yearcode = Orders.YEarcode and Ordersstk.Type = Orders.Type and Ordersstk.prefix = Orders.prefix and " _
            & "  Ordersstk.srl = Orders.srl inner join master on ordersstk.party = master.code inner join itemmaster on ordersstk.code = itemmaster.code " _
            & "   Where Ordersstk.Yearcode+ Ordersstk.Type + Ordersstk.Prefix + Ordersstk.Sno + Ordersstk.srl not in (Select Distinct Workorder.Woparent From Workorder) " _
            & "  and Ordersstk.Subtype ='OS' and Ordersstk.Type in ('OEP','ODP','SDT','SPP','SPR','SET','DTF','SDB','DPF','SEB','WES','WDS')  And Ordersstk.Pending>1 And Ordersstk.cancFlag =0 and Ordersstk.closeflag =0 " _
            & "  and Ordersstk.Docdate Between '01-Apr-2020' and GetDate() "
    
    CnnDatabase.Execute mStr
    
    mStr = "Select Srl,SNo,Convert(Varchar(10),Docdate,103) as Docdate,Party,Code,xOd,xThk,xGrade,xLength,xSpec,Pending,Pending*Rate as Amt from TMPOAWO "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.FixedCols = 1
    
    GridOA.Cols = 13
    i = 0
    GridOA.Rows = GridOA.Rows + 1
    GridOA.TextMatrix(i, 1) = "OA No"
    GridOA.TextMatrix(i, 2) = "OA Sno"
    GridOA.TextMatrix(i, 3) = "Date"
    GridOA.TextMatrix(i, 4) = "Party Name"
    GridOA.TextMatrix(i, 5) = "Product Code"
    GridOA.TextMatrix(i, 6) = "OD"
    GridOA.TextMatrix(i, 7) = "THK"
    GridOA.TextMatrix(i, 8) = "GRADE"
    GridOA.TextMatrix(i, 9) = "LENGTH"
    GridOA.TextMatrix(i, 10) = "SPEC."
    GridOA.TextMatrix(i, 11) = "Pending Qty"
    GridOA.TextMatrix(i, 12) = "Pending Amt"
    i = 1
    GridOA.Rows = GridOA.Rows + 1
    If mRs.EOF <> True Then
       Do While mRs.EOF <> True
            GridOA.TextMatrix(i, 1) = mRs.Fields(0)
            GridOA.TextMatrix(i, 2) = mRs.Fields(1)
            GridOA.TextMatrix(i, 3) = mRs.Fields(2)
            GridOA.TextMatrix(i, 4) = mRs.Fields(3)
            GridOA.TextMatrix(i, 5) = mRs.Fields(4)
            GridOA.TextMatrix(i, 6) = mRs.Fields(5)
            GridOA.TextMatrix(i, 7) = mRs.Fields(6)
            GridOA.TextMatrix(i, 8) = mRs.Fields(7)
            GridOA.TextMatrix(i, 9) = mRs.Fields(8)
            GridOA.TextMatrix(i, 10) = mRs.Fields(9)
            GridOA.TextMatrix(i, 11) = Round(mRs.Fields(10), 2)
            GridOA.TextMatrix(i, 12) = Round(mRs.Fields(11), 0)
            i = i + 1
            GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
       Loop
    End If
    mRs.Close
    
    
'    For x = 0 To GridOA.Rows - 1
'        For i = 1 To GridOA.Cols - 1
'            GridOA.ColWidth(i) = TextWidth(GridOA.TextMatrix(x, i)) + 500
'        Next
'    Next
    GridOA.Left = CmdOABook.Width + 500
    GridOA.Height = FrmDashBoard.Height - 1000
    GridOA.Width = FrmDashBoard.Width - (700 + CmdOABook.Width)
    'GridOA.Rows = GridOA.Rows + 1
    GridOA.Rows = GridOA.Rows - 1
    mRow = GridOA.Rows - 1
    GridOA.Cols = 19
    GridOA.TextMatrix(mRow - 1, 1) = "TOTAL"
    GridOA.TextMatrix(mRow - 1, 11) = Round(Val(FindValue("Select isnull(Sum(Pending),0) from TMPOAWO")), 0)
    GridOA.TextMatrix(mRow - 1, 12) = Round(Val(FindValue("Select isnull(Sum(Amt),0) from TMPOAWO")), 0)
      For i = 1 To GridOA.Cols - 1
            GridOA.Col = i
            GridOA.Row = mRow - 1
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &HC0FFC0
           
      Next
      
      For i = 1 To GridOA.Rows - 1
            GridOA.Col = 11
            GridOA.Row = mRow - i
            GridOA.CellAlignment = vbLeftJustify
            GridOA.ColAlignment = vbLeftJustify
      Next
      
      For i = 1 To GridOA.Rows - 1
            GridOA.Col = 12
            GridOA.Row = mRow - i
            GridOA.ColAlignment = vbLeftJustify
            GridOA.CellAlignment = vbLeftJustify
      Next
      
      
    'GridOA.Rows = GridOA.Rows + 1
    
    
'
'    GridOA.TextMatrix(i, 1) = "OA No"
'    GridOA.TextMatrix(i, 2) = "OA Sno"
'    GridOA.TextMatrix(i, 3) = "Date"
'    GridOA.TextMatrix(i, 4) = "Party Name"
'    GridOA.TextMatrix(i, 5) = "Product Code"
'    GridOA.TextMatrix(i, 6) = "OD"
'    GridOA.TextMatrix(i, 7) = "THK"
'    GridOA.TextMatrix(i, 8) = "GRADE"
'    GridOA.TextMatrix(i, 9) = "LENGTH"
'    GridOA.TextMatrix(i, 10) = "SPEC."
'    GridOA.TextMatrix(i, 11) = "Pending Qty"
'    GridOA.TextMatrix(i, 12) = "Pending Amt"
    GridOA.ColWidth(1) = 1000
    GridOA.ColWidth(2) = 800
    GridOA.ColWidth(3) = 1300
    GridOA.ColWidth(4) = 4000
    GridOA.ColWidth(5) = 800
    GridOA.ColWidth(6) = 800
    GridOA.ColWidth(7) = 800
    GridOA.ColWidth(8) = 1600
    GridOA.ColWidth(9) = 1000
    GridOA.ColWidth(10) = 1000
    GridOA.ColWidth(11) = 1500
    GridOA.ColWidth(12) = 1500
    
    
    GridOA.FixedCols = 3
    GridOA.Cols = 13
End Sub

Private Sub Form_Load()
    Dim mStr As String, mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Me.Height = frmmain.Height
    
    
   ' MsgBox " " + CStr(Screen.Width) + "", vbOKOnly
    CmdOABook_Click
End Sub

Private Sub GridGRN_Click()
'   If GridGRN.ColSel = 8 And GridGRN.RowSel = 3 Then
'        If GridGRN.Height <> 1600 Then
'            mHeight = GridGRN.Height
'            GridGRN.Height = 1600
'            GridGRN.TextMatrix(GridGRN.RowSel, GridGRN.ColSel) = "+"
'            GridGRN.CellFontBold = True
'            GridGRN.CellFontSize = 15
'        Else
'            GridGRN.Height = mHeight
'            GridGRN.TextMatrix(GridGRN.RowSel, GridGRN.ColSel) = "-"
'            GridGRN.CellFontBold = True
'            GridGRN.CellFontSize = 15
'        End If
'   End If
End Sub

Private Sub GridIndent_Click()
'   If GridINdent.ColSel = 10 And GridINdent.RowSel = 3 Then
'        If GridINdent.Height <> 1600 Then
'            mHeight = GridINdent.Height
'            GridINdent.Height = 1600
'            GridINdent.TextMatrix(GridINdent.RowSel, GridINdent.ColSel) = "+"
'            GridINdent.CellFontBold = True
'            GridINdent.CellFontSize = 15
'        Else
'            GridINdent.Height = mHeight
'            GridINdent.TextMatrix(GridINdent.RowSel, GridINdent.ColSel) = "-"
'            GridINdent.CellFontBold = True
'            GridINdent.CellFontSize = 15
'        End If
'   End If
End Sub

Private Sub GridDom_Click()
    If GridDom.RowSel = 3 And (GridDom.ColSel = 1 Or GridDom.ColSel = 2) Then
                If GridDom.Height <> 4000 Then
                    GridDom.Height = 4000
                    Grid.Top = GridDom.Height + 1500
                Else
                    GridDom.Height = GridDom.Rows * 500
                    Grid.Top = GridDom.Height - 1000
                End If
    End If
End Sub

Private Sub GridFittings_Click()
'     If GridFittings.RowSel = 3 And GridFittings.ColSel = 1 Then
'        If Grid.Visible = False And GridDom.Visible = False Then
'        Else
'            If GridDom.Visible = False Then
'                If GridFittings.Left = Grid.Left Then
'                    GridFittings.Left = GridOA.Width + Grid.Width + CmdOABook.Width + 400
'                Else
'                    GridFittings.Left = Grid.Left
'                End If
'            Else
'                If GridFittings.Left = GridDom.Left Then
'                    GridFittings.Left = GridOA.Width + GridDom.Width + CmdOABook.Width + 400
'                Else
'                    GridFittings.Left = GridDom.Left
'                End If
'            End If
'        End If
'    End If
End Sub

Private Sub GridOA_DblClick()
    Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mCol As Integer
    Set Excel = New Excel.Application
    Set WorkBook = Excel.Workbooks.Add
    Set wSheet = WorkBook.ActiveSheet
    With wSheet.Rows
        mRow = 3
        Dim n As Integer, i As Integer
        For i = 0 To GridOA.Rows - 1
            mCol = 2
            For n = GridOA.FixedCols To GridOA.Cols - 1
                If GridOA.ColWidth(n) > 50 Then
                    .Cells(mRow, mCol) = GridOA.TextMatrix(i, n)
                    mCol = mCol + 1
                End If
            Next
            mRow = mRow + 1
        Next
        mRow = mRow + 1
        For i = 0 To GridFittings.Rows - 1
            mCol = 2
            For n = GridFittings.FixedCols To GridFittings.Cols - 1
                If GridFittings.ColWidth(n) > 50 Then
                    .Cells(mRow, mCol) = GridFittings.TextMatrix(i, n)
                    mCol = mCol + 1
                End If
            Next
            mRow = mRow + 1
        Next
        mRow = mRow + 1
        For i = 0 To GridPO.Rows - 1
            mCol = 2
            For n = GridPO.FixedCols To GridPO.Cols - 1
                If GridPO.ColWidth(n) > 50 Then
                    .Cells(mRow, mCol) = GridPO.TextMatrix(i, n)
                    mCol = mCol + 1
                End If
            Next
            mRow = mRow + 1
        Next
        mRow = mRow + 1
        For i = 0 To Grid.Rows - 1
            mCol = 2
            For n = Grid.FixedCols To Grid.Cols - 1
                If Grid.ColWidth(n) > 50 Then
                    .Cells(mRow, mCol) = Grid.TextMatrix(i, n)
                    mCol = mCol + 1
                End If
            Next
            mRow = mRow + 1
        Next
        
        wSheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True
End Sub

Private Sub GridPo_Click()
'   If GridPo.ColSel = 10 And GridPo.RowSel = 1 Then
'        If GridPo.Height <> 900 Then
'            mHeight1 = GridPo.Height
'            GridPo.Height = 900
'            GridPo.TextMatrix(GridPo.RowSel, GridPo.ColSel) = "+"
'            GridPo.CellFontBold = True
'            GridPo.CellFontSize = 15
'        Else
'            GridPo.Height = mHeight1
'            GridPo.TextMatrix(GridPo.RowSel, GridPo.ColSel) = "-"
'            GridPo.CellFontBold = True
'            GridPo.CellFontSize = 15
'        End If
'   End If
End Sub

Private Sub GridOA_Click()
    If GridOA.RowSel = 3 And (GridOA.ColSel = 1 Or GridOA.ColSel = 2) Then
                If GridOA.Height <> 4000 Then
                    GridOA.Height = 4000
                    GridPO.Top = GridOA.Height + 1500
                Else
                    GridOA.Height = GridOA.Rows * 500
                    GridPO.Top = GridOA.Height - 1000
                End If
    End If
End Sub

 
Private Function GetPending3261()
    Dim i As Integer
    If GridDom.Rows = 2 Then GridDom.Rows = 4
    GridDom.TextMatrix(1, 1) = "Code"
    GridDom.TextMatrix(1, 2) = "Pending"
    GridDom.TextMatrix(1, 3) = "Value"
    GridDom.TextMatrix(0, 4) = "CURRENT MONTH"
    GridDom.TextMatrix(0, 5) = "CURRENT MONTH"
    GridDom.TextMatrix(1, 4) = "Pending"
    GridDom.TextMatrix(1, 5) = "Value"
    GridDom.TextMatrix(2, 1) = "DOMESTIC "
    GridDom.TextMatrix(2, 2) = "DOMESTIC "
    GridDom.TextMatrix(2, 3) = "DOMESTIC "
    GridDom.TextMatrix(2, 4) = "DOMESTIC "
    GridDom.TextMatrix(2, 5) = "DOMESTIC "
    GridDom.TextMatrix(0, 1) = "AS ON DATE"
    GridDom.TextMatrix(0, 2) = "AS ON DATE"
    GridDom.TextMatrix(0, 3) = "AS ON DATE"
    GridDom.Col = 2
    GridDom.Row = 0
    GridDom.CellForeColor = vbBlack
    GridDom.CellFontBold = True
    GridDom.CellBackColor = &HC0FFC0
    GridDom.CellAlignment = vbCenter
    GridDom.Col = 1
    GridDom.Row = 0
    GridDom.MergeCells = flexMergeFree
    GridDom.MergeRow(0) = True
    GridDom.CellBackColor = &HC0FFC0
    GridDom.TextMatrix(2, 0) = "-"
    GridDom.MergeRow(2) = True
    GridDom.Row = 1
    GridDom.Col = 1
    GridDom.CellBackColor = &HC0FFC0
    GridDom.Row = 1
    GridDom.Col = 2
    GridDom.CellBackColor = &HC0FFC0
    GridDom.Row = 1
    GridDom.Col = 3
    GridDom.CellBackColor = &HC0FFC0
    GridDom.Row = 1
    GridDom.Col = 4
    GridDom.CellBackColor = &HC0FFC0
    GridDom.Row = 1
    GridDom.Col = 5
    GridDom.CellBackColor = &HC0FFC0
    GridDom.Row = 1
    For i = 1 To 5
        GridDom.Col = i
        GridDom.Row = 2
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
        GridDom.CellBackColor = vbGreen
    Next
    GridDom.Col = 4
    GridDom.Row = 0
    GridDom.CellForeColor = vbBlack
    GridDom.CellBackColor = &HC0FFC0
    GridDom.CellFontBold = True
    GridDom.MergeCells = flexMergeFree
    GridDom.MergeRow(0) = True
    For i = 4 To 5
        GridDom.Col = i
        GridDom.Row = 0
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
        GridDom.CellBackColor = &HC0FFC0
    Next
    For i = 1 To 3
        GridDom.Col = i
        GridDom.Row = 0
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 9
        GridDom.CellBackColor = &HC0FFC0
    Next
    
    For i = 1 To GridDom.Cols - 1
        GridDom.Col = i
        GridDom.Row = 1
        GridDom.CellAlignment = flexAlignCenterTop
        GridDom.CellFontBold = True
        GridDom.CellFontSize = 8
        GridDom.CellForeColor = vbBlack
    Next
    GridDom.Rows = GridDom.Rows + 1
    
    
    mOatype = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 And  Ordersstk.Code not in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573'))"
    
    Dim mRs As New ADODB.Recordset
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = 3
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridDom.TextMatrix(i, 1) = "TOTAL"
            GridDom.Row = i
            GridDom.Col = 1
            GridDom.CellBackColor = &H8000000F
            GridDom.CellFontBold = True
            GridDom.Row = i
            GridDom.Col = 2
            GridDom.CellBackColor = &H8000000F
            GridDom.CellFontBold = True
            GridDom.Row = i
            GridDom.Col = 3
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.Row = i
            GridDom.Col = 4
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.Row = i
            GridDom.Col = 5
            GridDom.CellFontBold = True
            GridDom.CellBackColor = &H8000000F
            GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridDom.Rows = 10
    i = i + 1
    mStr = "   Select  Ordersstk.Code,  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 group by Ordersstk.code "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridDom.TextMatrix(4, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(4, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(4, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(4, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSUS" Or mRs.Fields(0) = "SSTS" Then
                GridDom.TextMatrix(5, 2) = Val(GridDom.TextMatrix(5, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(5, 3) = Val(GridDom.TextMatrix(5, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(5, 4) = Val(GridDom.TextMatrix(5, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(5, 5) = Val(GridDom.TextMatrix(5, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridDom.TextMatrix(6, 2) = Val(GridDom.TextMatrix(6, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(6, 3) = Val(GridDom.TextMatrix(6, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(6, 4) = Val(GridDom.TextMatrix(6, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(6, 5) = Val(GridDom.TextMatrix(6, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSSET" Or mRs.Fields(0) = "SSEST" Then
                GridDom.TextMatrix(7, 2) = Val(GridDom.TextMatrix(7, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(7, 3) = Val(GridDom.TextMatrix(7, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(7, 4) = Val(GridDom.TextMatrix(7, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(7, 5) = Val(GridDom.TextMatrix(7, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSWET" Then
                GridDom.TextMatrix(8, 2) = Val(GridDom.TextMatrix(8, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(8, 3) = Val(GridDom.TextMatrix(8, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(8, 4) = Val(GridDom.TextMatrix(8, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(8, 5) = Val(GridDom.TextMatrix(8, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSPW" Or mRs.Fields(0) = "SSUW" Or mRs.Fields(0) = "SSWT" Then
                GridDom.TextMatrix(9, 2) = Val(GridDom.TextMatrix(9, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(9, 3) = Val(GridDom.TextMatrix(9, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(9, 4) = Val(GridDom.TextMatrix(9, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(9, 5) = Val(GridDom.TextMatrix(9, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            End If
    
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    GridDom.TextMatrix(4, 1) = "SSPS"
                GridDom.TextMatrix(5, 1) = "SSTS & SSUS"
                GridDom.TextMatrix(6, 1) = "SSBS"
                GridDom.TextMatrix(7, 1) = "E.P.SEAMLESS"
                GridDom.TextMatrix(8, 1) = "E.P.WELDED"
                GridDom.TextMatrix(9, 1) = "WELDED"
                
    GridDom.Rows = GridDom.Rows + 1
    i = 10
    
    'Flanges Domestic
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 and Ordersstk.Code Like 'SSFC%' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    'i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "FLANGES"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "FLANGES"
                GridDom.TextMatrix(i, 2) = "0"
                GridDom.TextMatrix(i, 3) = "0"
                GridDom.TextMatrix(i, 4) = "0"
                GridDom.TextMatrix(i, 5) = "0"
    End If
    mRs.Close
    
    '10 Domestic
    GridDom.Rows = GridDom.Rows + 1
    i = GridDom.Rows - 1
    
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom10.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    'i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "10"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "10"
                GridDom.TextMatrix(i, 2) = "0"
                GridDom.TextMatrix(i, 3) = "0"
                GridDom.TextMatrix(i, 4) = "0"
                GridDom.TextMatrix(i, 5) = "0"
    End If
    mRs.Close
    '11 Domestic
    GridDom.Rows = GridDom.Rows + 1
    i = GridDom.Rows - 1
    
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom11.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    'i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "11"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "11"
                GridDom.TextMatrix(i, 2) = "0"
                GridDom.TextMatrix(i, 3) = "0"
                GridDom.TextMatrix(i, 4) = "0"
                GridDom.TextMatrix(i, 5) = "0"
    End If
    mRs.Close
    '20
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom20.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending>00 And Ordersstk.Code in (select code from itemmaster where grp in ('100573')) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "20"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "20"
    End If
    mRs.Close
'24
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom24.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending>00 And Ordersstk.Code in (select code from itemmaster where grp in ('100573')) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "24"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "24"
    End If
    mRs.Close

    '40 Domestic
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom40.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "40"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "40"
    End If
    mRs.Close
    '42
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom42.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "42"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "42"
    End If
    mRs.Close
    '44
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom44.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "44"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "44"
    End If
    mRs.Close
    '60
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom60.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  and ordersstk.Code like 'SSFC%'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "60"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "60"
    End If
    mRs.Close
    '61
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom61.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode   And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  and ordersstk.Code like 'SSFC%'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "61"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "61"
    End If
    mRs.Close
    
    '70
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom70.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode   And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "70"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "70"
    End If
    mRs.Close
    '71
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom71.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode   And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "71"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "71"
    End If
    mRs.Close
    '72
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom72.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode   And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "72"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "72"
    End If
    mRs.Close
    '73
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom73.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode   And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "73"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "73"
    End If
    mRs.Close
    
    'Srinox
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode   And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1 And Party = '079114319'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "Srinox"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
'32
'    Dim i As Integer
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    'Dim mOAType As String
    
    mOatype = ReadFile1(App.Path + "\TfatOaTypeDom.inf")
    
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.xOd ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSWET','SSSET','SSWT','SSPW','SSUW') Group By Xod"
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select ' ',Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAmt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=32.00"
    'Dim mRs As New ADODB.Recordset
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridDom.ColWidth(0) = 1600
    GridDom.RowHeight(0) = 450
    GridDom.GridLinesFixed = flexGridNone
    GridDom.Width = frmmain.Width - 600
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "32 & Below"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "32 & Below"
    
    End If
    mRs.Close
    '61
    GridDom.Rows = GridDom.Rows + 1
    i = i + 1
    
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    
    mStr = "   Select Ordersstk.xOd ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOatype + ")  And Pending> 1  And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSWET','SSSET','SSWT','SSPW','SSUW') Group By Xod"
    
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select ' ',Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAmt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=61.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridDom.ColWidth(0) = 1600
    GridDom.RowHeight(0) = 300
    GridDom.GridLinesFixed = flexGridNone
    GridDom.Width = frmmain.Width - 600
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridDom.TextMatrix(i, 1) = "61 & Below"
                GridDom.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridDom.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridDom.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridDom.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            mRs.MoveNext
        Loop
    Else
                GridDom.TextMatrix(i, 1) = "61 & Below"
    
    End If
    mRs.Close
    m = 0
    For n = 1 To GridDom.Cols - 1
        GridDom.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridDom.Width = m
    m = 0
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    
    GridDom.Height = GridDom.Rows * 500
    GridDom.Top = 0
    GridDom.ColWidth(0) = 0
    GridOA.Width = m
    GridOA.Height = GridOA.Rows * 500
    GridOA.Top = 0
    Gridsales.Top = 0
    GridOA.Left = CmdOABook.Width + 250
    GridOA.ColWidth(0) = 0
    GridDom.Left = GridOA.Width + CmdOABook.Width + 800
    Gridsales.Height = Gridsales.Rows * 450
    Gridsales.FixedRows = 1
    GridOA.Gridlines = flexGridFlat
    Gridsales.Gridlines = flexGridFlat
    GridOAProd.Visible = False
    Gridsales.Left = GridDom.Width + GridOA.Width + CmdOABook.Width + 1500
  '  GridDom.Rows = 28
  '  GridOA.Rows = 28
    Gridsales.Top = GridOA.Top
    GridDom.FixedRows = 1
    'GridOA.Left = CmdOABook.Width + 1000
    'GridSales.Left = GridOA.Left
   ' Gridsales.Rows = GridOA.Rows
    GridFittings.Visible = True
    GetFittingPending
End Function

Private Function GetMonthlyBookingExp()
    Dim mRs As New ADODB.Recordset, mOatype As String
    Dim mYearCode As String
    GridOA.Left = CmdOABook.Width + Gridsales.Width + 500
    Gridsales.Width = frmmain.Width - CmdOABook.Width
    Gridsales.ScrollBars = flexScrollBarBoth
    GridOA.Visible = False
    GridOAProd.Visible = True
    GridOAProd.Top = Gridsales.Height
    GridOAProd.Left = Gridsales.Left
    GridOAProd.Rows = 4
    GridOAProd.Cols = 28
    GridOAProd.Width = Gridsales.Width
    
    mYearCode = GetYearCodeOld(Now)
    'mYearCode = mYearCode - 1
    'mYearCode = "00" + CStr(mYearCode)
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
     mStr = " Select 'Total' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And  YearCode= '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And  YearCode= '" + mYearCode + "' Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And  YearCode= '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And  YearCode= '" + mYearCode + "' Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And  YearCode= '" + mYearCode + "' Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot, Round(Sum(Case When Month(Docdate) = 2 And  YearCode= '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And  YearCode= '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And  YearCode= '" + mYearCode + "' Then Abs(Qty*rate) Else 0 End),0) as Maramt  " _
    & " from Ordersstk  Where  Branch = 'HO' And  YearCode= '" + mYearCode + "' and cancflag = 0  And Subtype = 'OS'  And  Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) "
    'Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST') And
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.Cols = 28:    GridOAProd.Rows = 4:    GridOAProd.FixedRows = 3:    GridOAProd.Col = 0:    GridOAProd.Row = 0
    GridOAProd.CellFontBold = True:    GridOAProd.CellFontSize = 11:    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontName = "Tahoma":    GridOAProd.CellFontUnderline = True:    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450:    GridOAProd.GridLinesFixed = flexGridDots:    GridOAProd.Width = frmmain.Width - 600
    For i = 1 To 3
        GridOAProd.Col = i
        GridOAProd.Row = 1
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 9
    Next
    For z = 1 To 27
        GridOAProd.TextMatrix(1, z) = "Previous Year"
    Next
    GridOAProd.Col = 2:      GridOAProd.Row = 1:     GridOAProd.CellForeColor = vbBlack:     GridOAProd.CellFontBold = True
    GridOAProd.MergeCells = flexMergeFree:    GridOAProd.MergeRow(1) = True
    GridOAProd.TextMatrix(2, 2) = "Total": GridOAProd.TextMatrix(2, 3) = "Total"
    GridOAProd.Col = 2:    GridOAProd.Row = 2:    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True:    GridOAProd.MergeCells = flexMergeFree:    GridOAProd.MergeRow(2) = True
    GridOAProd.TextMatrix(3, 2) = "Qty":    GridOAProd.TextMatrix(3, 3) = "Value":    GridOAProd.TextMatrix(2, 4) = "April"
    GridOAProd.TextMatrix(2, 5) = "April":    GridOAProd.Col = 4:    GridOAProd.Row = 2:    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True:    GridOAProd.MergeCells = flexMergeFree:    GridOAProd.MergeRow(2) = True
    GridOAProd.TextMatrix(3, 4) = "Qty":    GridOAProd.TextMatrix(3, 5) = "Value"
    GridOAProd.TextMatrix(2, 6) = "May":    GridOAProd.TextMatrix(2, 7) = "May"
    GridOAProd.Col = 6:    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack:    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 8) = "June":    GridOAProd.TextMatrix(2, 9) = "June"
    GridOAProd.Col = 8:    GridOAProd.Row = 2:    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True:    GridOAProd.TextMatrix(2, 10) = "July":    GridOAProd.TextMatrix(2, 11) = "July"
    GridOAProd.Col = 10:    GridOAProd.Row = 2:
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 12) = "August"
    GridOAProd.TextMatrix(2, 13) = "August"
    GridOAProd.Col = 12
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 14) = "September"
    GridOAProd.TextMatrix(2, 15) = "September"
    GridOAProd.Col = 14
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 16) = "October"
    GridOAProd.TextMatrix(2, 17) = "October"
    GridOAProd.Col = 16
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 18) = "November"
    GridOAProd.TextMatrix(2, 19) = "November"
    GridOAProd.Col = 18
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 20) = "December"
    GridOAProd.TextMatrix(2, 21) = "December"
    GridOAProd.Col = 20
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 22) = "January"
    GridOAProd.TextMatrix(2, 23) = "January"
    GridOAProd.Col = 22
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 24) = "February"
    GridOAProd.TextMatrix(2, 25) = "February"
    GridOAProd.Col = 24
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(2, 26) = "March"
    GridOAProd.TextMatrix(2, 27) = "March"
    GridOAProd.Col = 26
    GridOAProd.Row = 2
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.CellFontBold = True
    GridOAProd.TextMatrix(3, 6) = "Qty"
    GridOAProd.TextMatrix(3, 7) = "Value"
    GridOAProd.TextMatrix(3, 8) = "Qty"
    GridOAProd.TextMatrix(3, 9) = "Value"
    GridOAProd.TextMatrix(3, 10) = "Qty"
    GridOAProd.TextMatrix(3, 11) = "Value"
    GridOAProd.TextMatrix(3, 12) = "Qty"
    GridOAProd.TextMatrix(3, 13) = "Value"
    GridOAProd.TextMatrix(3, 14) = "Qty"
    GridOAProd.TextMatrix(3, 15) = "Value"
    GridOAProd.TextMatrix(3, 16) = "Qty"
    GridOAProd.TextMatrix(3, 17) = "Value"
    GridOAProd.TextMatrix(3, 18) = "Qty"
    GridOAProd.TextMatrix(3, 19) = "Value"
    GridOAProd.TextMatrix(3, 20) = "Qty"
    GridOAProd.TextMatrix(3, 21) = "Value"
    GridOAProd.TextMatrix(3, 22) = "Qty"
    GridOAProd.TextMatrix(3, 23) = "Value"
    GridOAProd.TextMatrix(3, 24) = "Qty"
    GridOAProd.TextMatrix(3, 25) = "Value"
    GridOAProd.TextMatrix(3, 26) = "Qty"
    GridOAProd.TextMatrix(3, 27) = "Value"
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 2
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 8
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellBackColor = &HFFFFC0
    Next
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 3
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        GridOAProd.CellFontSize = 8
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellBackColor = &HFFFFC0
    Next
    GridOAProd.Rows = GridOAProd.Rows + 1
    GridOAProd.Col = 0
    GridOAProd.Row = 3
    GridOAProd.CellFontBold = True
    GridOAProd.CellFontSize = 10
    GridOAProd.CellForeColor = vbBlack
    GridOAProd.FixedRows = 2
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Rows = 6
    For z = 1 To 27
        GridOAProd.TextMatrix(4, z) = "EXPORT"
    Next
    GridOAProd.MergeCells = flexMergeFree
    GridOAProd.MergeRow(4) = True
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.Row = 4
        GridOAProd.Col = n
        GridOAProd.CellForeColor = vbBlack
        GridOAProd.CellFontBold = True
        GridOAProd.CellBackColor = vbGreen
        GridOAProd.CellAlignment = flexAlignCenterTop
    Next
    GridOAProd.Rows = 6
    i = 5
   If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = "Total"
            GridOAProd.Col = 1
            GridOAProd.Row = i
            GridOAProd.CellFontBold = True
            GridOAProd.CellBackColor = &HC0C0C0
            For n = 2 To GridOAProd.Cols - 1
                GridOAProd.TextMatrix(i, n) = mRs.Fields(n - 1)
                GridOAProd.Col = n
                GridOAProd.Row = i
                GridOAProd.CellFontBold = True
                GridOAProd.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    mOatype = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    mStr = " Select Code ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
    & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
    & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And YearCode= '" + mYearCode + "' and cancflag = 0 And  Subtype = 'OS'      And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar','SSESP','SSEST') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOatype + ")) And code not in (select code from itemmaster where grp in ('100573')) group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.Rows = GridOAProd.Rows + 4
         
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
        If mRs.Fields(0) = "SSPS" Then
            GridOAProd.TextMatrix(i, 1) = "SSPS"
            GridOAProd.TextMatrix(i, 2) = Val(GridOAProd.TextMatrix(i, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i, 3) = Val(GridOAProd.TextMatrix(i, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i, 4) = Val(GridOAProd.TextMatrix(i, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i, 5) = Val(GridOAProd.TextMatrix(i, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i, 6) = Val(GridOAProd.TextMatrix(i, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i, 7) = Val(GridOAProd.TextMatrix(i, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i, 8) = Val(GridOAProd.TextMatrix(i, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i, 9) = Val(GridOAProd.TextMatrix(i, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i, 10) = Val(GridOAProd.TextMatrix(i, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i, 11) = Val(GridOAProd.TextMatrix(i, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i, 12) = Val(GridOAProd.TextMatrix(i, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i, 13) = Val(GridOAProd.TextMatrix(i, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i, 14) = Val(GridOAProd.TextMatrix(i, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i, 15) = Val(GridOAProd.TextMatrix(i, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i, 16) = Val(GridOAProd.TextMatrix(i, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i, 17) = Val(GridOAProd.TextMatrix(i, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i, 18) = Val(GridOAProd.TextMatrix(i, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i, 19) = Val(GridOAProd.TextMatrix(i, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i, 20) = Val(GridOAProd.TextMatrix(i, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i, 21) = Val(GridOAProd.TextMatrix(i, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i, 22) = Val(GridOAProd.TextMatrix(i, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i, 23) = Val(GridOAProd.TextMatrix(i, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i, 24) = Val(GridOAProd.TextMatrix(i, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i, 25) = Val(GridOAProd.TextMatrix(i, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i, 26) = Val(GridOAProd.TextMatrix(i, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i, 27) = Val(GridOAProd.TextMatrix(i, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
            GridOAProd.TextMatrix(i + 1, 1) = "SSTS & SSUS"
            GridOAProd.TextMatrix(i + 1, 2) = Val(GridOAProd.TextMatrix(i + 1, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 1, 3) = Val(GridOAProd.TextMatrix(i + 1, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 1, 4) = Val(GridOAProd.TextMatrix(i + 1, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 1, 5) = Val(GridOAProd.TextMatrix(i + 1, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 1, 6) = Val(GridOAProd.TextMatrix(i + 1, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 1, 7) = Val(GridOAProd.TextMatrix(i + 1, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 1, 8) = Val(GridOAProd.TextMatrix(i + 1, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 1, 9) = Val(GridOAProd.TextMatrix(i + 1, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 1, 10) = Val(GridOAProd.TextMatrix(i + 1, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 1, 11) = Val(GridOAProd.TextMatrix(i + 1, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 1, 12) = Val(GridOAProd.TextMatrix(i + 1, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 1, 13) = Val(GridOAProd.TextMatrix(i + 1, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 1, 14) = Val(GridOAProd.TextMatrix(i + 1, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 1, 15) = Val(GridOAProd.TextMatrix(i + 1, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 1, 16) = Val(GridOAProd.TextMatrix(i + 1, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 1, 17) = Val(GridOAProd.TextMatrix(i + 1, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 1, 18) = Val(GridOAProd.TextMatrix(i + 1, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 1, 19) = Val(GridOAProd.TextMatrix(i + 1, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 1, 20) = Val(GridOAProd.TextMatrix(i + 1, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 1, 21) = Val(GridOAProd.TextMatrix(i + 1, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 1, 22) = Val(GridOAProd.TextMatrix(i + 1, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 1, 23) = Val(GridOAProd.TextMatrix(i + 1, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 1, 24) = Val(GridOAProd.TextMatrix(i + 1, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 1, 25) = Val(GridOAProd.TextMatrix(i + 1, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 1, 26) = Val(GridOAProd.TextMatrix(i + 1, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 1, 27) = Val(GridOAProd.TextMatrix(i + 1, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSBS" Then
            GridOAProd.TextMatrix(i + 2, 1) = "SSBS"
            GridOAProd.TextMatrix(i + 2, 2) = Val(GridOAProd.TextMatrix(i + 2, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 2, 3) = Val(GridOAProd.TextMatrix(i + 2, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 2, 4) = Val(GridOAProd.TextMatrix(i + 2, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 2, 5) = Val(GridOAProd.TextMatrix(i + 2, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 2, 6) = Val(GridOAProd.TextMatrix(i + 2, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 2, 7) = Val(GridOAProd.TextMatrix(i + 2, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 2, 8) = Val(GridOAProd.TextMatrix(i + 2, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 2, 9) = Val(GridOAProd.TextMatrix(i + 2, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 2, 10) = Val(GridOAProd.TextMatrix(i + 2, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 2, 11) = Val(GridOAProd.TextMatrix(i + 2, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 2, 12) = Val(GridOAProd.TextMatrix(i + 2, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 2, 13) = Val(GridOAProd.TextMatrix(i + 2, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 2, 14) = Val(GridOAProd.TextMatrix(i + 2, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 2, 15) = Val(GridOAProd.TextMatrix(i + 2, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 2, 16) = Val(GridOAProd.TextMatrix(i + 2, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 2, 17) = Val(GridOAProd.TextMatrix(i + 2, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 2, 18) = Val(GridOAProd.TextMatrix(i + 2, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 2, 19) = Val(GridOAProd.TextMatrix(i + 2, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 2, 20) = Val(GridOAProd.TextMatrix(i + 2, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 2, 21) = Val(GridOAProd.TextMatrix(i + 2, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 2, 22) = Val(GridOAProd.TextMatrix(i + 2, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 2, 23) = Val(GridOAProd.TextMatrix(i + 2, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 2, 24) = Val(GridOAProd.TextMatrix(i + 2, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 2, 25) = Val(GridOAProd.TextMatrix(i + 2, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 2, 26) = Val(GridOAProd.TextMatrix(i + 2, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 2, 27) = Val(GridOAProd.TextMatrix(i + 2, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "S.S. ROUND BAR" Or mRs.Fields(0) = "S.S.R.Bar" Then
            GridOAProd.TextMatrix(i + 3, 1) = "S.S.R.Bar"
            GridOAProd.TextMatrix(i + 3, 2) = Val(GridOAProd.TextMatrix(i + 3, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 3, 3) = Val(GridOAProd.TextMatrix(i + 3, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 3, 4) = Val(GridOAProd.TextMatrix(i + 3, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 3, 5) = Val(GridOAProd.TextMatrix(i + 3, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 3, 6) = Val(GridOAProd.TextMatrix(i + 3, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 3, 7) = Val(GridOAProd.TextMatrix(i + 3, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 3, 8) = Val(GridOAProd.TextMatrix(i + 3, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 3, 9) = Val(GridOAProd.TextMatrix(i + 3, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 3, 10) = Val(GridOAProd.TextMatrix(i + 3, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 3, 11) = Val(GridOAProd.TextMatrix(i + 3, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 3, 12) = Val(GridOAProd.TextMatrix(i + 3, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 3, 13) = Val(GridOAProd.TextMatrix(i + 3, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 3, 14) = Val(GridOAProd.TextMatrix(i + 3, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 3, 15) = Val(GridOAProd.TextMatrix(i + 3, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 3, 16) = Val(GridOAProd.TextMatrix(i + 3, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 3, 17) = Val(GridOAProd.TextMatrix(i + 3, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 3, 18) = Val(GridOAProd.TextMatrix(i + 3, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 3, 19) = Val(GridOAProd.TextMatrix(i + 3, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 3, 20) = Val(GridOAProd.TextMatrix(i + 3, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 3, 21) = Val(GridOAProd.TextMatrix(i + 3, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 3, 22) = Val(GridOAProd.TextMatrix(i + 3, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 3, 23) = Val(GridOAProd.TextMatrix(i + 3, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 3, 24) = Val(GridOAProd.TextMatrix(i + 3, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 3, 25) = Val(GridOAProd.TextMatrix(i + 3, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 3, 26) = Val(GridOAProd.TextMatrix(i + 3, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 3, 27) = Val(GridOAProd.TextMatrix(i + 3, 27)) + mRs.Fields(26)
         ElseIf mRs.Fields(0) = "SSESP" Or mRs.Fields(0) = "SSEST" Then
            GridOAProd.TextMatrix(i + 4, 1) = "SSESP & SSEST"
            GridOAProd.TextMatrix(i + 4, 2) = Val(GridOAProd.TextMatrix(i + 4, 2)) + mRs.Fields(1)
            GridOAProd.TextMatrix(i + 4, 3) = Val(GridOAProd.TextMatrix(i + 4, 3)) + mRs.Fields(2)
            GridOAProd.TextMatrix(i + 4, 4) = Val(GridOAProd.TextMatrix(i + 4, 4)) + mRs.Fields(3)
            GridOAProd.TextMatrix(i + 4, 5) = Val(GridOAProd.TextMatrix(i + 4, 5)) + mRs.Fields(4)
            GridOAProd.TextMatrix(i + 4, 6) = Val(GridOAProd.TextMatrix(i + 4, 6)) + mRs.Fields(5)
            GridOAProd.TextMatrix(i + 4, 7) = Val(GridOAProd.TextMatrix(i + 4, 7)) + mRs.Fields(6)
            GridOAProd.TextMatrix(i + 4, 8) = Val(GridOAProd.TextMatrix(i + 4, 8)) + mRs.Fields(7)
            GridOAProd.TextMatrix(i + 4, 9) = Val(GridOAProd.TextMatrix(i + 4, 9)) + mRs.Fields(8)
            GridOAProd.TextMatrix(i + 4, 10) = Val(GridOAProd.TextMatrix(i + 4, 10)) + mRs.Fields(9)
            GridOAProd.TextMatrix(i + 4, 11) = Val(GridOAProd.TextMatrix(i + 4, 11)) + mRs.Fields(10)
            GridOAProd.TextMatrix(i + 4, 12) = Val(GridOAProd.TextMatrix(i + 4, 12)) + mRs.Fields(11)
            GridOAProd.TextMatrix(i + 4, 13) = Val(GridOAProd.TextMatrix(i + 4, 13)) + mRs.Fields(12)
            GridOAProd.TextMatrix(i + 4, 14) = Val(GridOAProd.TextMatrix(i + 4, 14)) + mRs.Fields(13)
            GridOAProd.TextMatrix(i + 4, 15) = Val(GridOAProd.TextMatrix(i + 4, 15)) + mRs.Fields(14)
            GridOAProd.TextMatrix(i + 4, 16) = Val(GridOAProd.TextMatrix(i + 4, 16)) + mRs.Fields(15)
            GridOAProd.TextMatrix(i + 4, 17) = Val(GridOAProd.TextMatrix(i + 4, 17)) + mRs.Fields(16)
            GridOAProd.TextMatrix(i + 4, 18) = Val(GridOAProd.TextMatrix(i + 4, 18)) + mRs.Fields(17)
            GridOAProd.TextMatrix(i + 4, 19) = Val(GridOAProd.TextMatrix(i + 4, 19)) + mRs.Fields(18)
            GridOAProd.TextMatrix(i + 4, 20) = Val(GridOAProd.TextMatrix(i + 4, 20)) + mRs.Fields(19)
            GridOAProd.TextMatrix(i + 4, 21) = Val(GridOAProd.TextMatrix(i + 4, 21)) + mRs.Fields(20)
            GridOAProd.TextMatrix(i + 4, 22) = Val(GridOAProd.TextMatrix(i + 4, 22)) + mRs.Fields(21)
            GridOAProd.TextMatrix(i + 4, 23) = Val(GridOAProd.TextMatrix(i + 4, 23)) + mRs.Fields(22)
            GridOAProd.TextMatrix(i + 4, 24) = Val(GridOAProd.TextMatrix(i + 4, 24)) + mRs.Fields(23)
            GridOAProd.TextMatrix(i + 4, 25) = Val(GridOAProd.TextMatrix(i + 4, 25)) + mRs.Fields(24)
            GridOAProd.TextMatrix(i + 4, 26) = Val(GridOAProd.TextMatrix(i + 4, 26)) + mRs.Fields(25)
            GridOAProd.TextMatrix(i + 4, 27) = Val(GridOAProd.TextMatrix(i + 4, 27)) + mRs.Fields(26)
         End If
         ''SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar'
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    GridOAProd.TextMatrix(i + 4, 1) = "SSESP & SSEST"
    i = i + 5
    
    'If GridOAProd.TextMatrix(i + 4, 1) = "" Then
    '    If GridOAProd.TextMatrix(i + 3, 1) = "" Then
    '        i = i + 3
    '    Else
    '        i = i + 4
    '    End If
    'Else
    '    i = i + 5
    'End If
    
    GridOAProd.Rows = GridOAProd.Rows + 1
    'Fittings previous year
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsExp.inf")
    mStr = " Select 'Fittings' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
        & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MayTot," _
        & " Round(Sum(Case When Month(Docdate) = 5 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
        & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JunTot," _
        & " Round(Sum(Case When Month(Docdate) = 6 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
        & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as JulyTot," _
        & " Round(Sum(Case When Month(Docdate) = 7 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
        & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as AugTot," _
        & " Round(Sum(Case When Month(Docdate) = 8 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
        & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty) Else 0 End),0) as SepTot," _
        & " Round(Sum(Case When Month(Docdate) = 9 And YearCode = '" + mYearCode + "' -1 Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
        & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as OctTot," _
        & " Round(Sum(Case When Month(Docdate) = 10 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
        & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as NovTot," _
        & " Round(Sum(Case When Month(Docdate) = 11 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
        & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as DecTot," _
        & " Round(Sum(Case When Month(Docdate) = 12 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
        & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as JanTot," _
        & " Round(Sum(Case When Month(Docdate) = 1 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
        & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as FebTot," _
        & " Round(Sum(Case When Month(Docdate) = 2 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
        & " Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YearCode = '" + mYearCode + "'  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And YearCode= '" + mYearCode + "'  and cancflag = 0 And  Subtype = 'OS'  And Type in (" + mOatype + ") And code in (select code from itemmaster where grp in ('100573')) "
        
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOAProd.TextMatrix(i, 1) = mRs.Fields(0)
            GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridOAProd.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridOAProd.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridOAProd.TextMatrix(i, 8) = IIf(IsNull(mRs.Fields(7)) = True, 0, mRs.Fields(7))
            GridOAProd.TextMatrix(i, 9) = IIf(IsNull(mRs.Fields(8)) = True, 0, mRs.Fields(8))
            GridOAProd.TextMatrix(i, 10) = IIf(IsNull(mRs.Fields(9)) = True, 0, mRs.Fields(9))
            GridOAProd.TextMatrix(i, 11) = IIf(IsNull(mRs.Fields(10)) = True, 0, mRs.Fields(10))
            GridOAProd.TextMatrix(i, 12) = IIf(IsNull(mRs.Fields(11)) = True, 0, mRs.Fields(11))
            GridOAProd.TextMatrix(i, 13) = IIf(IsNull(mRs.Fields(12)) = True, 0, mRs.Fields(12))
            GridOAProd.TextMatrix(i, 14) = IIf(IsNull(mRs.Fields(13)) = True, 0, mRs.Fields(13))
            GridOAProd.TextMatrix(i, 15) = IIf(IsNull(mRs.Fields(14)) = True, 0, mRs.Fields(14))
            GridOAProd.TextMatrix(i, 16) = IIf(IsNull(mRs.Fields(15)) = True, 0, mRs.Fields(15))
            GridOAProd.TextMatrix(i, 17) = IIf(IsNull(mRs.Fields(16)) = True, 0, mRs.Fields(16))
            GridOAProd.TextMatrix(i, 18) = IIf(IsNull(mRs.Fields(17)) = True, 0, mRs.Fields(17))
            GridOAProd.TextMatrix(i, 19) = IIf(IsNull(mRs.Fields(18)) = True, 0, mRs.Fields(18))
            GridOAProd.TextMatrix(i, 20) = IIf(IsNull(mRs.Fields(19)) = True, 0, mRs.Fields(19))
            GridOAProd.TextMatrix(i, 21) = IIf(IsNull(mRs.Fields(20)) = True, 0, mRs.Fields(20))
            GridOAProd.TextMatrix(i, 22) = IIf(IsNull(mRs.Fields(21)) = True, 0, mRs.Fields(21))
            GridOAProd.TextMatrix(i, 23) = IIf(IsNull(mRs.Fields(22)) = True, 0, mRs.Fields(22))
            GridOAProd.TextMatrix(i, 24) = IIf(IsNull(mRs.Fields(23)) = True, 0, mRs.Fields(23))
            GridOAProd.TextMatrix(i, 25) = IIf(IsNull(mRs.Fields(24)) = True, 0, mRs.Fields(24))
            GridOAProd.TextMatrix(i, 26) = IIf(IsNull(mRs.Fields(25)) = True, 0, mRs.Fields(25))
            GridOAProd.TextMatrix(i, 27) = IIf(IsNull(mRs.Fields(26)) = True, 0, mRs.Fields(26))
            i = i + 1
            GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    For i = 1 To GridOAProd.Rows - 1
        For n = 1 To GridOAProd.Cols - 1
            GridOAProd.ColWidth(n) = 1300
            If i > 5 Then
            GridOAProd.Row = i
            GridOAProd.Col = n
            GridOAProd.CellBackColor = vbWhite
            End If
        Next
    Next
    GridOAProd.Left = Gridsales.Left:    GridOAProd.ColWidth(0) = 0:    Gridsales.ScrollBars = flexScrollBarBoth:    GridOAProd.Visible = True:    Gridsales.Visible = True:    GridOAProd.Top = Gridsales.Top + Gridsales.Height + 500
    GridOAProd.Height = GridOAProd.Rows * 500: GridOAProd.Width = Gridsales.Width
    GridOAProd.Top = Gridsales.Height
    GridOAProd.Rows = Gridsales.Rows: GridOAProd.ScrollBars = flexScrollBarBoth: GridOAProd.Height = Gridsales.Height
    GridOAProd.Rows = GridOAProd.Rows - 1
    Gridsales.Rows = Gridsales.Rows - 1
    Gridsales.Height = GridOAProd.Height
    Gridsales.Width = Gridsales.Width - 1000
    GridOAProd.Width = Gridsales.Width
    
    GridOAProd.FixedCols = 4
    Gridsales.FixedCols = 4
    GridOAProd.GridLinesFixed = flexGridInset
    Gridsales.GridLinesFixed = flexGridInset
    GridOAProd.FixedRows = 2
    Gridsales.FixedRows = 2
    Gridsales.BorderStyle = flexBorderSingle
    GridOAProd.BorderStyle = flexBorderSingle
    
    For z = 4 To Gridsales.Cols - 1
        Gridsales.TextMatrix(1, z) = " "
    Next
    Gridsales.MergeRow(4) = True
    For z = 4 To GridOAProd.Cols - 1
        GridOAProd.TextMatrix(1, z) = " "
    Next
    GridOAProd.MergeRow(4) = True
    
    For z = 1 To Gridsales.Cols - 1
        Gridsales.TextMatrix(0, z) = " "
    Next
    Gridsales.MergeRow(0) = True
    For z = 1 To GridOAProd.Cols - 1
        GridOAProd.TextMatrix(0, z) = " "
    Next
    GridOAProd.MergeRow(0) = True
    
End Function


Private Sub GridSales_Click()
    If Gridsales.RowSel = 1 And Gridsales.ColSel = 1 Then
        If Grid.Visible = False And GridDom.Visible = False Then
        Else
            If GridDom.Visible = False Then
                If Gridsales.Left = Grid.Left Then
                    Gridsales.Left = GridOA.Width + Grid.Width + CmdOABook.Width + 400
                Else
                    Gridsales.Left = Grid.Left
                End If
            Else
                If Gridsales.Left = GridDom.Left Then
                    Gridsales.Left = GridOA.Width + GridDom.Width + CmdOABook.Width + 400
                Else
                    Gridsales.Left = GridDom.Left
                End If
            End If
        End If
    ElseIf Gridsales.RowSel = 3 And (Gridsales.ColSel = 1 Or Gridsales.ColSel = 2) Then
            If Gridsales.RowSel = 3 And Gridsales.ColSel = 1 Then
                If Gridsales.Height <> 4000 Then
                    Gridsales.Height = 4000
                    GridFittings.Top = Gridsales.Height + 1500
                Else
                    Gridsales.Height = Gridsales.Rows * 500
                    GridFittings.Top = Gridsales.Height - 1000
                End If
            End If
    End If
    'GridDom.Visible = False
End Sub

Private Function GetFittingPendingPO()
       Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    Dim mOatype As String
    GridFittings.Rows = 3
    GridFittings.Cols = 8
    GridFittings.ColWidth(0) = 0
    GridFittings.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 4) = "CURRENT YEAR FITTINGS"
    GridFittings.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    GridFittings.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    GridFittings.TextMatrix(0, 7) = "CURRENT MONTH FITTINGS"
    GridFittings.Col = 1
    GridFittings.Row = 0
    GridFittings.CellForeColor = vbBlack
    GridFittings.CellFontBold = True
    GridFittings.CellAlignment = vbCenter
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(0) = True
    For i = 1 To 7
        GridFittings.Col = i
        GridFittings.Row = 0
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
    Next
    GridFittings.TextMatrix(1, 2) = "Pending (Kgs)"
    GridFittings.TextMatrix(1, 3) = "Pending (Pcs)"
    GridFittings.TextMatrix(1, 4) = "Value"
    GridFittings.TextMatrix(1, 5) = "Pending (Kgs)"
    GridFittings.TextMatrix(1, 6) = "Pending (Pcs)"
    GridFittings.TextMatrix(1, 7) = "Value"
    For i = 1 To 7
        GridFittings.Col = i
        GridFittings.Row = 1
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
        GridFittings.CellBackColor = &HC0FFC0
    Next
    GridFittings.TextMatrix(2, 1) = "Domestic & Export"
    GridFittings.TextMatrix(2, 2) = "Domestic & Export"
    GridFittings.TextMatrix(2, 3) = "Domestic & Export"
    GridFittings.TextMatrix(2, 4) = "Domestic & Export"
    GridFittings.TextMatrix(2, 5) = "Domestic & Export"
    GridFittings.TextMatrix(2, 6) = "Domestic & Export"
    GridFittings.TextMatrix(2, 7) = "Domestic & Export"
    For i = 1 To 7
        GridFittings.Col = i
        GridFittings.Row = 2
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
        GridFittings.CellBackColor = vbGreen
    Next
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(2) = True
    i = 3
    GridFittings.Rows = 4
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittings.inf")
    
    If FindValue("Select isnull(Name,'') from sysobjects where name = 'TmpOrder123'") <> "" Then
        CnnDatabase.Execute "Drop table TmpOrder123"
    End If
    
    mStr = "  Select Case When Itemmaster.GRP ='100573' then 'Fittings' Else 'Flanges' End as Descr,Type,Pending as [Pending (Kgs)],Qty2 - isnull((Select isnull(Sum(Abs(Qty2)),0) From Stock S Where Branch='HO' And Yearcode>='00101042017' And Subtype='IC' " _
        & " And OrdNumber = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl),0)  as [Pending (Pcs)], " _
        & " Round(Pending*Rate,0) as Amt,Case When Month(Docdate) = Month(Getdate()) And Year(Ordersstk.docdate)= Year(getdate()) Then Pending  Else 0 End as [CurrMon Pend (Kgs)], " _
        & " Case When Month(Docdate) = Month(Getdate())  And Year(Ordersstk.docdate)= Year(getdate()) Then Qty2-isnull((Select isnull(Sum(Abs(Qty2)),0) From Stock S Where Branch='HO' And Yearcode>='00101042017' And Subtype='IC' " _
        & " And OrdNumber = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl),0) Else 0 End as [CurrMon Pend (Pcs)], " _
        & "(Case When Month(Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End) as [CurrMonAmt] " _
        & " into TmpOrder123 From Ordersstk  Inner JOin Itemmaster On Itemmaster.code = Ordersstk.code  Where Branch='HO' And SubType = 'OP' And Pending>0 and type in (" + mOatype + ") " _
        & " And Closeflag=0 and cancflag = 0  And Ordersstk.Code in (Select Code from ItemMaster Where Flag='L' And GRP in ( '100573')) " _
        & " group by pending,Qty2,rate,MONTH(Docdate),yearcode,type,Ordersstk.prefix,sno,srl,year(docdate),Itemmaster.GRP "
    
    CnnDatabase.Execute mStr
    
    mStr = "Select DEscr,Round(Sum([Pending (Kgs)]),0) as PKgs,Round(Sum([Pending (Pcs)]),0) as Ppcs,Round(SUM(Amt),0) as Amt," _
        & " Round(sum([CurrMon Pend (Kgs)]),0) as  Cpkgs,Round(sum([CurrMon Pend (Pcs)]),0) as Cppcs,Round(sum([CurrMonAmt]),0) as CurrAmt from TmpOrder123 Where Type in (" + mOatype + ") Group By Descr "
    
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridFittings.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(0)) = True, "", mRs.Fields(0))
            GridFittings.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridFittings.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridFittings.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridFittings.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridFittings.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridFittings.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridFittings.Rows = GridFittings.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    
    
    
    
    
    'Domestic
    Grid.Rows = 3
    Grid.Cols = 8
    Grid.ColWidth(0) = 0
    Grid.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 4) = "CURRENT YEAR FITTINGS"
    Grid.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    Grid.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    Grid.TextMatrix(0, 7) = "CURRENT MONTH FITTINGS"
    Grid.Col = 1
    Grid.Row = 0
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.CellAlignment = vbCenter
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(0) = True
    For i = 1 To 7
        Grid.Col = i
        Grid.Row = 0
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
    Next
    Grid.TextMatrix(1, 2) = "Pending (Kgs)"
    Grid.TextMatrix(1, 3) = "Pending (Pcs)"
    Grid.TextMatrix(1, 4) = "Value"
    Grid.TextMatrix(1, 5) = "Pending (Kgs)"
    Grid.TextMatrix(1, 6) = "Pending (Pcs)"
    Grid.TextMatrix(1, 7) = "Value"
    For i = 1 To 7
        Grid.Col = i
        Grid.Row = 1
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = &HC0FFC0
    Next
    i = 2
    Grid.TextMatrix(2, 1) = "Domestic"
    Grid.TextMatrix(2, 2) = "Domestic"
    Grid.TextMatrix(2, 3) = "Domestic"
    Grid.TextMatrix(2, 4) = "Domestic"
    Grid.TextMatrix(2, 5) = "Domestic"
    Grid.TextMatrix(2, 6) = "Domestic"
    Grid.TextMatrix(2, 7) = "Domestic"
    For i = 1 To 7
        Grid.Col = i
        Grid.Row = 2
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
        Grid.CellBackColor = vbGreen
    Next
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(2) = True
    i = 2
    i = i + 1
    Grid.Rows = Grid.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsDom.inf")
    
    mStr = "Select Descr,Round(Sum([Pending (Kgs)]),0) as PKgs,Round(Sum([Pending (Pcs)]),0) as Ppcs,Round(SUM(Amt),0) as Amt," _
        & " Round( sum([CurrMon Pend (Kgs)]),0) as Cpkgs,Round(sum([CurrMon Pend (Pcs)]),0) as Cppcs,Round(sum([CurrMonAmt]),0) as CurrAmt from TmpOrder123 Where Type in (" + mOatype + ")  Group By Descr "
    
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Grid.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            Grid.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            Grid.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            Grid.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            Grid.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            Grid.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            Grid.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            Grid.Rows = Grid.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    
    'Export
    GridPO.Rows = 3
    GridPO.Cols = 8
    GridPO.ColWidth(0) = 0
    GridPO.TextMatrix(0, 1) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 2) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 3) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 4) = "CURRENT YEAR FITTINGS"
    GridPO.TextMatrix(0, 5) = "CURRENT MONTH FITTINGS"
    GridPO.TextMatrix(0, 6) = "CURRENT MONTH FITTINGS"
    GridPO.TextMatrix(0, 7) = "CURRENT MONTH FITTINGS"
    GridPO.Col = 1
    GridPO.Row = 0
    GridPO.CellForeColor = vbBlack
    GridPO.CellFontBold = True
    GridPO.CellAlignment = vbCenter
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(0) = True
    For i = 1 To 7
        GridPO.Col = i
        GridPO.Row = 0
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
    Next
    GridPO.TextMatrix(1, 2) = "Pending (Kgs)"
    GridPO.TextMatrix(1, 3) = "Pending (Pcs)"
    GridPO.TextMatrix(1, 4) = "Value"
    GridPO.TextMatrix(1, 5) = "Pending (Kgs)"
    GridPO.TextMatrix(1, 6) = "Pending (Pcs)"
    GridPO.TextMatrix(1, 7) = "Value"
    For i = 1 To 7
        GridPO.Col = i
        GridPO.Row = 1
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = &HC0FFC0
    Next
    i = 2
    GridPO.TextMatrix(2, 1) = "Import"
    GridPO.TextMatrix(2, 2) = "Import"
    GridPO.TextMatrix(2, 3) = "Import"
    GridPO.TextMatrix(2, 4) = "Import"
    GridPO.TextMatrix(2, 5) = "Import"
    GridPO.TextMatrix(2, 6) = "Import"
    GridPO.TextMatrix(2, 7) = "Import"
    For i = 1 To 7
        GridPO.Col = i
        GridPO.Row = 2
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = vbGreen
    Next
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(2) = True
    i = 2
    i = i + 1
    GridPO.Rows = GridPO.Rows + 1
    mOatype = ReadFile1(App.Path + "\TfatOaTypeFittingsExp.inf")
    
    mStr = "Select Descr,Round(Sum([Pending (Kgs)]),0) as PKgs,round(Sum([Pending (Pcs)]),0) as Ppcs,Round(SUM(Amt),0) as Amt," _
        & " Round(sum([CurrMon Pend (Kgs)]),0) Cpkgs,round(sum([CurrMon Pend (Pcs)]),0) as Cppcs,Round(sum([CurrMonAmt]),0) as CurrAmt from TmpOrder123 Where Type in (" + mOatype + ") Group By Descr "
    
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridPO.TextMatrix(i, 1) = IIf(IsNull(mRs.Fields(0)) = True, "", mRs.Fields(0))
            GridPO.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridPO.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridPO.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridPO.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridPO.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridPO.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(6)) = True, 0, mRs.Fields(6))
            GridPO.Rows = GridPO.Rows + 1
            i = i + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    GridPO.Left = GridOA.Left
    
    
    Grid.Top = GridPO.Top
    GridPO.Rows = GridPO.Rows - 1
    GridPO.Height = (GridPO.Rows) * 500
    Grid.Height = (Grid.Rows) * 500
    GridFittings.Height = (GridFittings.Rows) * 500
    
    
    
    
    GridPO.ColWidth(6) = 1500
    GridPO.ColWidth(1) = 1500
    GridPO.ColWidth(2) = 1500
    GridPO.ColWidth(3) = 1500
    GridPO.ColWidth(4) = 1500
    GridPO.ColWidth(5) = 1500
    GridPO.ColWidth(7) = 1500
    GridPO.ColWidth(0) = 0
    GridFittings.ColWidth(6) = 1500
    GridFittings.ColWidth(7) = 1500
    GridFittings.ColWidth(1) = 1500
    GridFittings.ColWidth(2) = 1500
    GridFittings.ColWidth(3) = 1500
    GridFittings.ColWidth(4) = 1500
    GridFittings.ColWidth(5) = 1500
    GridFittings.ColWidth(0) = 0
    
    Grid.ColWidth(6) = 1500
    Grid.ColWidth(1) = 1500
    Grid.ColWidth(2) = 1500
    Grid.ColWidth(3) = 1500
    Grid.ColWidth(4) = 1500
    Grid.ColWidth(5) = 1500
    Grid.ColWidth(7) = 1500
    Grid.ColWidth(0) = 0
    
    GridPO.ColWidth(6) = 1500
    GridPO.ColWidth(1) = 1500
    GridPO.ColWidth(2) = 1500
    GridPO.ColWidth(3) = 1500
    GridPO.ColWidth(4) = 1500
    GridPO.ColWidth(5) = 1500
    GridPO.ColWidth(7) = 1500
    
     
    GridPO.Visible = True
    Grid.Visible = True
    GridFittings.Visible = True
    
    'GridDom.Rows = GridDom.Rows - 2
    GridDom.Height = GridOA.Height
    
    
    GridFittings.Width = Gridsales.Width
    GridPO.Width = GridFittings.Width
    Grid.Width = GridFittings.Width
    
    'Gridsales.Width = GridPO.Width
    'GridOA.Width = Gridsales.Width
    'GridDom.Width = Gridsales.Width
    GridPO.Left = GridOA.Left
    GridFittings.Left = Gridsales.Left
    Grid.Left = GridDom.Left
    GridFittings.Top = Gridsales.Height + 500
    GridPO.Top = GridFittings.Top
    Grid.Top = GridPO.Top
    
    GridOA.Left = CmdOABook.Width + 100
    GridOA.ColWidth(0) = 0
    For n = 1 To GridPO.Cols - 1
        GridPO.ColWidth(n) = 1200
        Grid.ColWidth(n) = 1200
        GridFittings.ColWidth(n) = 1200
    Next
    GridPO.Width = 7 * 1250
    Grid.Width = GridPO.Width
    GridFittings.Width = Grid.Width
    GridFittings.Height = (GridFittings.Rows) * 500
    Grid.Height = GridFittings.Height
    GridPO.Height = GridFittings.Height
    GridOA.Left = GridPO.Left
    GridOA.GridLinesFixed = flexGridInset
    GridDom.GridLinesFixed = flexGridInset
    Gridsales.GridLinesFixed = flexGridInset
    
    GridOA.Width = GridPO.Width + 100
    GridDom.Width = Grid.Width + 100
    Gridsales.Width = GridFittings.Width + 100

End Function
Private Function GetPurFittings()
    GridFittings.Visible = True:     frmmain.StatusBar1.Panels(1).text = "PURCHASE"
    GridPO.Visible = True
    GridDom.Visible = False
    GridFittings.Visible = True
    GridFittings.ScrollBars = flexScrollBarBoth
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    GridFittings.Clear
    GridPO.Clear
    Grid.Visible = False
    'GridPOProd.Clear
    'GridPOProd.FixedCols = 0
    GridFittings.FixedCols = 0
    Dim mtype As String
    mtype = ReadFile1(App.Path + "\TfatPurTypeFittings.inf")
   
    'mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Code in (Select Code from ItemMaster Where Flag='L' And GRP in ('100573')) "
    mStr = "Select isnull(Round(Sum(abs(Qty)),0),0) as Qty,isnull(Round(Sum(abs(Qty2)),0),0) as Qty2,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty) Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty2) Else 0 End),0),0) as CurrmnthQty2,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0),0) as CurrmnthAmt From Stock  Inner JOin Itemmaster On Itemmaster.code = Stock.code  Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Itemmaster.GRP in ( '100573')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridFittings.Cols = 8
    GridFittings.Rows = 4
    GridFittings.FixedRows = 3
    GridFittings.Col = 0
    GridFittings.Row = 0
    GridFittings.CellFontBold = True
    GridFittings.CellFontSize = 11
    GridFittings.CellForeColor = vbBlack
    GridFittings.CellFontName = "Tahoma"
    GridFittings.CellFontUnderline = True
    GridFittings.ColWidth(0) = 1600
    GridFittings.RowHeight(0) = 450
    GridFittings.GridLinesFixed = flexGridDots
    
    GridFittings.Width = frmmain.Width - 600
  Dim i As Integer
    For i = 1 To 4
        GridFittings.Col = i
        GridFittings.Row = 0
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
    Next
    GridFittings.TextMatrix(0, 1) = "CURRENT YEAR"
    GridFittings.TextMatrix(0, 2) = "CURRENT YEAR"
    GridFittings.TextMatrix(0, 3) = "CURRENT YEAR"
    GridFittings.TextMatrix(0, 4) = "CURRENT YEAR"
    GridFittings.Col = 2
    GridFittings.Row = 0
    GridFittings.CellForeColor = vbBlack
    GridFittings.CellFontBold = True
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(0) = True
    
    GridFittings.TextMatrix(1, 2) = "Qty (Kgs)"
    GridFittings.TextMatrix(1, 3) = "Qty (Pcs)"
    GridFittings.TextMatrix(1, 4) = "Value"
    
    GridFittings.TextMatrix(1, 5) = "Qty (Kgs)"
    GridFittings.TextMatrix(1, 6) = "Qty (Pcs)"
    GridFittings.TextMatrix(1, 7) = "Value"
    
    GridFittings.TextMatrix(0, 5) = "CURRENT MONTH"
    GridFittings.TextMatrix(0, 6) = "CURRENT MONTH"
    GridFittings.TextMatrix(0, 7) = "CURRENT MONTH"
    GridFittings.Col = 4
    GridFittings.Row = 0
    GridFittings.CellForeColor = vbBlack
    GridFittings.CellFontBold = True
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(0) = True
    For i = 1 To 7
        GridFittings.Col = i
        GridFittings.Row = 0
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 9
    Next
    
    
    For i = 1 To GridFittings.Cols - 1
        GridFittings.Col = i
        GridFittings.Row = 1
        GridFittings.CellAlignment = flexAlignCenterTop
        GridFittings.CellFontBold = True
        GridFittings.CellFontSize = 8
        GridFittings.CellForeColor = vbBlack
    Next
    
    
    GridFittings.Rows = GridFittings.Rows + 1
    
    'GridFittings.TextMatrix(1, 0) = "Purchase"
    
    GridFittings.Col = 0
    GridFittings.Row = 2
    GridFittings.CellFontBold = True
    GridFittings.CellFontSize = 10
    GridFittings.CellForeColor = vbBlack
   
    GridFittings.FixedRows = 1
    'GridFittings.GridLinesFixed = flexGridNone
    'GridFittings.Rows = GridFittings.Rows + 1
    
    i = 3
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridFittings.TextMatrix(i, 1) = "Total"
            GridFittings.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridFittings.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridFittings.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridFittings.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridFittings.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridFittings.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            GridFittings.CellBackColor = &H8000000F
            GridFittings.CellFontBold = True
            
            GridFittings.Row = i
            GridFittings.Col = 1
            GridFittings.CellBackColor = &H8000000F
            GridFittings.CellFontBold = True
            
            GridFittings.Row = i
            GridFittings.Col = 2
            GridFittings.CellBackColor = &H8000000F
            GridFittings.CellFontBold = True
            GridFittings.Row = i
            GridFittings.Col = 3
            GridFittings.CellFontBold = True
            GridFittings.CellBackColor = &H8000000F
            GridFittings.Row = i
            GridFittings.Col = 4
            GridFittings.CellFontBold = True
            GridFittings.CellBackColor = &H8000000F
            GridFittings.Row = i
            GridFittings.Col = 5
            GridFittings.CellFontBold = True
            GridFittings.CellBackColor = &H8000000F
            GridFittings.Row = i
            GridFittings.Col = 6
            GridFittings.CellFontBold = True
            GridFittings.CellBackColor = &H8000000F
            GridFittings.Row = i
            GridFittings.Col = 7
            GridFittings.CellFontBold = True
            GridFittings.CellBackColor = &H8000000F
             i = i + 1
            GridFittings.Rows = GridFittings.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    Dim n As Integer, m As Integer
    For n = 1 To GridFittings.Cols - 1
        GridFittings.ColWidth(n) = 1700
        m = m + 1300
    Next

    GridFittings.Height = GridFittings.Rows * 450
    
    Dim Y As Integer
    For n = 2 To 2
        For Y = 1 To GridFittings.Cols - 1
            GridFittings.Col = Y
            GridFittings.Row = n
            GridFittings.CellBackColor = vbGreen
        Next
    Next
    For n = 0 To 1
        For Y = 1 To GridFittings.Cols - 1
            GridFittings.Col = Y
            GridFittings.Row = n
            GridFittings.CellBackColor = &HC0FFC0
        Next
    Next
    For n = 1 To 1
        For Y = 1 To GridFittings.Cols - 1
            GridFittings.Col = Y
            GridFittings.Row = n
            GridFittings.CellBackColor = &HC0FFC0
        Next
    Next
    GridFittings.Rows = 8
    GridFittings.TextMatrix(2, 1) = "IMPORT & DOMESTIC"
    GridFittings.TextMatrix(2, 2) = "IMPORT & DOMESTIC"
    GridFittings.TextMatrix(2, 3) = "IMPORT & DOMESTIC"
    GridFittings.TextMatrix(2, 4) = "IMPORT & DOMESTIC"
    GridFittings.TextMatrix(2, 5) = "IMPORT & DOMESTIC"
    GridFittings.TextMatrix(2, 6) = "IMPORT & DOMESTIC"
    GridFittings.TextMatrix(2, 7) = "IMPORT & DOMESTIC"
    GridFittings.Col = 1
    GridFittings.Row = 2
    GridFittings.CellAlignment = flexAlignCenterTop
    GridFittings.CellBackColor = vbGreen
    GridFittings.CellFontBold = True
    GridFittings.MergeCells = flexMergeFree
    GridFittings.MergeRow(2) = True
   
    GridFittings.Row = 0
    GridFittings.Col = 1
    GridFittings.CellBackColor = &HC0FFC0
    GridFittings.CellFontBold = True
            
    GridFittings.Rows = GridFittings.Rows - 1
    
    
    
    mStr = "Select Case When Itemmaster.GRP ='100573' then 'Fittings' Else 'Flanges' End  as code,isnull(Round(Sum(abs(Qty)),0),0) as Qty,isnull(Round(Sum(abs(Qty2)),0),0) as Qty2,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty) Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty2) Else 0 End),0),0) as CurrmnthQty2,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0),0) as CurrmnthAmt From Stock  Inner JOin Itemmaster On Itemmaster.code = Stock.code  Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Itemmaster.GRP in ( '100573') Group By Itemmaster.GRP "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    i = 5
    
    GridFittings.FixedRows = 0
    GridFittings.FixedCols = 0
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
           GridFittings.TextMatrix(i, 1) = mRs.Fields(0)
           GridFittings.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
           GridFittings.TextMatrix(i, 3) = mRs.Fields(2)
           GridFittings.TextMatrix(i, 4) = mRs.Fields(3)
           GridFittings.TextMatrix(i, 5) = mRs.Fields(4)
           GridFittings.TextMatrix(i, 6) = mRs.Fields(5)
           GridFittings.TextMatrix(i, 7) = mRs.Fields(6)
            
            
            GridFittings.Col = 1
            GridFittings.Row = i
            GridFittings.BackColor = vbWhite
            GridFittings.Col = 2
            GridFittings.Row = i
            GridFittings.BackColor = vbWhite
            GridFittings.Col = 3
            GridFittings.Row = i
            GridFittings.BackColor = vbWhite
            GridFittings.Col = 4
            GridFittings.Row = i
            GridFittings.BackColor = vbWhite
            GridFittings.Col = 5
            GridFittings.Row = i
            GridFittings.BackColor = vbWhite
            GridFittings.Col = 6
            GridFittings.Row = i
            GridFittings.BackColor = vbWhite
            GridFittings.Col = 7
            GridFittings.Row = i
            GridFittings.BackColor = vbWhite
            i = i + 1
            GridFittings.Rows = GridFittings.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    m = 0
    
    For n = 1 To GridFittings.Cols - 1
        GridFittings.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    GridFittings.Height = GridFittings.Rows * 500
    GridFittings.ColWidth(0) = 0
    GridFittings.RowHeight(0) = 450
    'GridFittings.GridLinesFixed = flexGridNone
    GridFittings.Width = frmmain.Width - 600
    m = 0
    For n = 0 To GridFittings.Cols - 1
        GridFittings.ColWidth(n) = 1700
        m = m + 1700
    Next
    
    GridFittings.Width = m
    'GridPOProd.Height = GridPOProd.Rows * 500
    'GridPOProd.Cols = 6
    'GridFittings.ColWidth(0) = 0
    'GridPOProd.ColWidth(0) = 0
    GridFittings.Left = 100
    'GridPOProd.Left = 100
    GridPO.Cols = 8
    GridPO.Rows = 4
    GridPO.FixedRows = 1
    GridPO.Col = 0
    GridPO.Row = 0
    GridPO.CellFontBold = True
    GridPO.CellFontSize = 11
    GridPO.CellForeColor = vbBlack
    GridPO.CellFontName = "Tahoma"
    GridPO.CellFontUnderline = True
    'GridPO.ColWidth(0) = 1600
    'GridPO.RowHeight(0) = 450
    'GridPO.GridLinesFixed = flexGridDots
    
    'GridPO.Width = frmmain.Width - 600
    'GridPO.Width = GridPOProd.Width
    'GridPO.Left = GridPOProd.Width
    'GridPO.Top = GridPOProd.Top
    'GridPO.Cols = GridPOProd.Cols
    'Dim i As Integer
    
    
    For i = 1 To GridPO.Cols - 1
        GridPO.Col = i
        GridPO.Row = 0
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = &HC0FFC0
    Next
    
    GridPO.Col = 2
    GridPO.Row = 0
    GridPO.CellForeColor = vbBlack
    GridPO.CellFontBold = True
    
    
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(0) = True
    GridPO.TextMatrix(0, 1) = "CURRENT YEAR"
    GridPO.TextMatrix(0, 2) = "CURRENT YEAR"
    GridPO.TextMatrix(0, 3) = "CURRENT YEAR"
    GridPO.TextMatrix(0, 4) = "CURRENT YEAR"
    
    GridPO.TextMatrix(0, 5) = "CURRENT MONTH"
    GridPO.TextMatrix(0, 6) = "CURRENT MONTH"
    GridPO.TextMatrix(0, 7) = "CURRENT MONTH"
    
    GridPO.TextMatrix(1, 1) = "Code"
    GridPO.TextMatrix(1, 2) = "Qty (Kgs)"
    GridPO.TextMatrix(1, 3) = "Qty (Pcs)"
    GridPO.TextMatrix(1, 4) = "Value"
    
    
    
    GridPO.TextMatrix(1, 5) = "Qty (Kgs)"
    GridPO.TextMatrix(1, 6) = "Qty (Pcs)"
    GridPO.TextMatrix(1, 7) = "Value"
    
     
    
    GridPO.Row = 1
    GridPO.Col = 1
    GridPO.CellBackColor = &HC0FFC0
    GridPO.Row = 1
    GridPO.Col = 2
    GridPO.CellBackColor = &HC0FFC0
    GridPO.Row = 1
    GridPO.Col = 3
    GridPO.CellBackColor = &HC0FFC0
    GridPO.Row = 1
    GridPO.Col = 4
    GridPO.CellBackColor = &HC0FFC0
    GridPO.Row = 1
    GridPO.Col = 5
    GridPO.CellBackColor = &HC0FFC0
    GridPO.Row = 1
    GridPO.Col = 6
    GridPO.CellBackColor = &HC0FFC0
    GridPO.Row = 1
    GridPO.Col = 7
    GridPO.CellBackColor = &HC0FFC0
    GridPO.Row = 1
    
    
    GridPO.TextMatrix(2, 1) = "IMPORT "
    GridPO.TextMatrix(2, 2) = "IMPORT "
    GridPO.TextMatrix(2, 3) = "IMPORT "
    GridPO.TextMatrix(2, 4) = "IMPORT "
    GridPO.TextMatrix(2, 5) = "IMPORT "
    GridPO.TextMatrix(2, 6) = "IMPORT "
    GridPO.TextMatrix(2, 7) = "IMPORT "
    GridPO.TextMatrix(2, 0) = "-"
    GridPO.MergeRow(2) = True
    For i = 1 To GridPO.Cols - 1
        GridPO.Col = i
        GridPO.Row = 2
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = vbGreen
    Next
    
    GridPO.Col = 4
    GridPO.Row = 0
    GridPO.CellForeColor = vbBlack
    GridPO.CellBackColor = &HC0FFC0
    GridPO.CellFontBold = True
    GridPO.MergeCells = flexMergeFree
    GridPO.MergeRow(0) = True
    
    For i = 1 To 7
        GridPO.Col = i
        GridPO.Row = 0
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = &HC0FFC0
    Next
    
    
    For i = 1 To GridPO.Cols - 1
        GridPO.Col = i
        GridPO.Row = 1
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 8
        GridPO.CellForeColor = vbBlack
    Next
    
    
    GridPO.Rows = GridPO.Rows + 1
    
    
    GridPO.Col = 0
    GridPO.Row = 2
    GridPO.CellFontBold = True
    GridPO.CellFontSize = 10
    GridPO.CellForeColor = vbBlack
   
    GridPO.FixedRows = 1
    'GridPO.GridLinesFixed = flexGridNone
    
    
    GridOAProd.Visible = False
    
     mtype = ReadFile1(App.Path + "\TfatPurTypeImpFittings.inf")
   
    'mStr = "Select isnull(Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0),0) as Qty,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Code in  (Select Code from ItemMaster Where Flag='L' And GRP in ('100498', '100573')) "
    mStr = "Select isnull(Round(Sum(abs(Qty)),0),0) as Qty,isnull(Round(Sum(abs(Qty2)),0),0) as Qty2,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty) Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty2) Else 0 End),0),0) as CurrmnthQty2,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0),0) as CurrmnthAmt From Stock  Inner JOin Itemmaster On Itemmaster.code = Stock.code  Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Itemmaster.GRP in ( '100573')  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    'GridPO.ColWidth(0) = 1600
    'GridPO.RowHeight(0) = 450
    'GridPO.GridLinesFixed = flexGridNone
    
    'GridPO.Width = frmmain.Width - 600
        
    'GridPO.Rows = 8
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridPO.Rows = 24
    GridPO.Top = GridFittings.Top
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridPO.TextMatrix(3, 1) = "TOTAL"
            GridPO.Row = 3
            GridPO.Col = 1
            GridPO.CellBackColor = &H8000000F
            GridPO.CellFontBold = True
            GridPO.Row = 3
            GridPO.Col = 2
            GridPO.CellBackColor = &H8000000F
            GridPO.CellFontBold = True
            GridPO.Row = 3
            GridPO.Col = 3
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.Row = 3
            GridPO.Col = 4
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.Row = 3
            GridPO.Col = 5
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.Row = 3
            GridPO.Col = 6
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.Row = 3
            GridPO.Col = 7
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.TextMatrix(3, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridPO.TextMatrix(3, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridPO.TextMatrix(3, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridPO.TextMatrix(3, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridPO.TextMatrix(3, 6) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridPO.TextMatrix(3, 7) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    i = 5
    'mStr = "Select 'Fittings & Flanges' as Code,isnull(Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0),0) as Qty,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And Code in  (Select Code from ItemMaster Where Flag='L' And GRP in ('100498', '100573'))"
    mStr = "Select Case When Itemmaster.GRP ='100573' then 'Fittings' Else 'Flanges' End  as code,isnull(Round(Sum(abs(Qty)),0),0) as Qty,isnull(Round(Sum(abs(Qty2)),0),0) as Qty2,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty) Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty2) Else 0 End),0),0) as CurrmnthQty2,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0),0) as CurrmnthAmt From Stock  Inner JOin Itemmaster On Itemmaster.code = Stock.code  Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Itemmaster.GRP in ( '100573') Group By Itemmaster.GRP "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridPO.TextMatrix(i, 1) = mRs.Fields(0)
                GridPO.TextMatrix(i, 2) = mRs.Fields(1)
                GridPO.TextMatrix(i, 3) = mRs.Fields(2)
                GridPO.TextMatrix(i, 4) = mRs.Fields(3)
                GridPO.TextMatrix(i, 5) = mRs.Fields(4)
                GridPO.TextMatrix(i, 6) = mRs.Fields(5)
                GridPO.TextMatrix(i, 7) = mRs.Fields(6)
                'mQty = mQty + mRs.Fields(1)
                'mVal = mVal + mRs.Fields(2)
                'mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                'mValCurrMonth = mValCurrMonth + mRs.Fields(4)
                i = i + 1
                GridPO.Rows = GridPO.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    'Domestic
    'Domestic
    GridPO.TextMatrix(i, 1) = "DOMESTIC "
    GridPO.TextMatrix(i, 2) = "DOMESTIC "
    GridPO.TextMatrix(i, 3) = "DOMESTIC "
    GridPO.TextMatrix(i, 4) = "DOMESTIC "
    GridPO.TextMatrix(i, 5) = "DOMESTIC "
    GridPO.TextMatrix(i, 6) = "DOMESTIC "
    GridPO.TextMatrix(i, 7) = "DOMESTIC "
    GridPO.TextMatrix(i, 0) = "-"
    GridPO.MergeRow(i) = True
    For n = 1 To GridPO.Cols - 1
        GridPO.Col = n
        GridPO.Row = i
        GridPO.CellAlignment = flexAlignCenterTop
        GridPO.CellFontBold = True
        GridPO.CellFontSize = 9
        GridPO.CellBackColor = vbGreen
    Next
    
    mtype = ReadFile1(App.Path + "\TfatPurTypeDomFittings.Inf")
    'mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And Code in  (Select Code from ItemMaster Where Flag='L' And GRP in ('100498', '100573')) "
    mStr = "Select isnull(Round(Sum(abs(Qty)),0),0) as Qty,isnull(Round(Sum(abs(Qty2)),0),0) as Qty2,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty) Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty2) Else 0 End),0),0) as CurrmnthQty2,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0),0) as CurrmnthAmt From Stock  Inner JOin Itemmaster On Itemmaster.code = Stock.code  Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Itemmaster.GRP in ( '100573') "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridPO.TextMatrix(i, 1) = "TOTAL"
            GridPO.Row = i
            GridPO.Col = 1
            GridPO.CellBackColor = &H8000000F
            GridPO.CellFontBold = True
            GridPO.Row = i
            GridPO.Col = 2
            GridPO.CellBackColor = &H8000000F
            GridPO.CellFontBold = True
            GridPO.Row = i
            GridPO.Col = 3
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.Row = i
            GridPO.Col = 4
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.Row = i
            GridPO.Col = 5
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.Row = i
            GridPO.Col = 6
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.Row = i
            GridPO.Col = 7
            GridPO.CellFontBold = True
            GridPO.CellBackColor = &H8000000F
            GridPO.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridPO.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridPO.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridPO.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridPO.TextMatrix(i, 6) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            GridPO.TextMatrix(i, 7) = IIf(IsNull(mRs.Fields(5)) = True, 0, mRs.Fields(5))
            mRs.MoveNext
        Loop
    End If
    mRs.Close



    'mStr = "Select 'Fittings & Flanges' as Code,isnull(Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0),0) as Qty,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in (" + mtype + ") And YearCode='" + mYearCode + "'   And Code in  (Select Code from ItemMaster Where Flag='L' And GRP in ('100498', '100573')) "
    
    mStr = "Select Case When Itemmaster.GRP ='100573' then 'Fittings' Else 'Flanges' End  as code,isnull(Round(Sum(abs(Qty)),0),0) as Qty,isnull(Round(Sum(abs(Qty2)),0),0) as Qty2,isnull(Round(Sum(abs(Amt)),0),0) as Value ,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty) Else 0 End),0),0) as CurrmnthQty,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then  abs(Qty2) Else 0 End),0),0) as CurrmnthQty2,isnull(Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0),0) as CurrmnthAmt From Stock  Inner JOin Itemmaster On Itemmaster.code = Stock.code  Where Branch='HO' And Type in (" + mtype + ") And YearCode = '" + mYearCode + "' And Itemmaster.GRP in ( '100573') Group By Itemmaster.GRP "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly

    'For n = i To 23
        For m = 1 To GridPO.Cols - 1
            GridPO.Col = m
            GridPO.Row = i
            GridPO.CellBackColor = vbWhite
        Next
    'Next
i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridPO.TextMatrix(i, 1) = mRs.Fields(0)
                GridPO.TextMatrix(i, 2) = mRs.Fields(1)
                GridPO.TextMatrix(i, 3) = mRs.Fields(2)
                GridPO.TextMatrix(i, 4) = mRs.Fields(3)
                GridPO.TextMatrix(i, 5) = mRs.Fields(4)
                GridPO.TextMatrix(i, 6) = mRs.Fields(5)
                GridPO.TextMatrix(i, 7) = mRs.Fields(6)
                   For m = 1 To GridPO.Cols - 1
                        GridPO.Col = m
                        GridPO.Row = i
                        GridPO.CellBackColor = vbWhite
                   Next
                i = i + 1
                GridPO.Rows = GridPO.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    For n = 0 To GridPO.Cols - 1
        GridPO.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridFittings.Cols = 7
    GridPO.Cols = 7
    Grid.Cols = 7
    
    GridPO.Height = GridPO.Rows * 450
    GridFittings.Height = GridFittings.Rows * 450
    GridFittings.Visible = True
    GridPO.Visible = True
    GridFittings.Top = Gridsales.Height + 500
    GridPO.Top = GridOA.Height + 500
    GridFittings.Left = Gridsales.Left
    GridPO.Left = GridOA.Left
    GridPO.ColWidth(0) = 0
    GridFittings.ColWidth(0) = 0
    GridPO.Rows = 10
    GridFittings.Width = Gridsales.Width
    GridPO.Width = GridOA.Width
    GridPO.Height = GridPO.Rows * 500
    
    For n = 1 To GridPO.Cols - 1
        GridPO.ColWidth(n) = 1400
        GridFittings.ColWidth(n) = 1400
    Next

    GridPO.ColWidth(0) = 0
    GridFittings.ColWidth(0) = 0
    GridPO.Width = 7 * 1250
    'Grid.Width = GridPO.Width
    GridFittings.Width = GridPO.Width
    GridFittings.Height = (GridFittings.Rows) * 510
    'Grid.Height = GridFittings.Height
    GridPO.Height = (GridPO.Rows) * 510
    GridFittings.Top = GridPO.Top
    GridPO.FixedRows = 1
    GridFittings.FixedRows = 1
    GridPO.GridLinesFixed = flexGridNone
    GridFittings.GridLinesFixed = flexGridNone
    Gridsales.Width = GridFittings.Width
    GridOA.Width = GridPO.Width
    
    GridOA.GridLinesFixed = flexGridInset
    GridDom.GridLinesFixed = flexGridInset
    Gridsales.GridLinesFixed = flexGridInset
    GridFittings.GridLinesFixed = flexGridInset
    GridPO.GridLinesFixed = flexGridInset
    Gridsales.Height = GridOA.Height
    GridOA.Width = GridPO.Width
    GridDom.Width = Grid.Width
    Gridsales.Width = GridFittings.Width
    GridFittings.Height = GridPO.Height
End Function

