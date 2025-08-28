VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmDashBoard 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Dashboard"
   ClientHeight    =   8925
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   15525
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
   ScaleHeight     =   8925
   ScaleWidth      =   15525
   WindowState     =   2  'Maximized
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridOA 
      Height          =   4935
      Left            =   1680
      TabIndex        =   10
      Top             =   120
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   8705
      _Version        =   393216
      Cols            =   4
      BackColorFixed  =   16777215
      BackColorBkg    =   16777215
      FocusRect       =   0
      FillStyle       =   1
      SelectionMode   =   1
      BorderStyle     =   0
      Appearance      =   0
      FormatString    =   "^|DESCRIPTION|>Date|>Amount"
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
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   4
   End
   Begin VB.CommandButton Command3 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
      Caption         =   "PO Booking RM"
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3240
      Width           =   1455
   End
   Begin VB.CommandButton CmdMonsales 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "Monthly Sales"
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2640
      Width           =   1455
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      Caption         =   "Monthly Booking OA"
      Height          =   615
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1920
      Width           =   1455
   End
   Begin VB.CommandButton CmdSales 
      Appearance      =   0  'Flat
      BackColor       =   &H0080C0FF&
      Caption         =   "Sales"
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1320
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      BackColor       =   &H0080FFFF&
      Caption         =   "Order Pending"
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   720
      Width           =   1455
   End
   Begin VB.CommandButton CmdOABook 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      Caption         =   "Order Booking"
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   120
      Width           =   1455
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridSales 
      Height          =   4575
      Left            =   11760
      TabIndex        =   2
      Top             =   120
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   8070
      _Version        =   393216
      BackColor       =   12648384
      RowHeightMin    =   450
      BackColorFixed  =   16777215
      ForeColorFixed  =   16711680
      BackColorBkg    =   16777215
      GridColor       =   8388608
      GridColorFixed  =   4210816
      GridLinesFixed  =   1
      GridLinesUnpopulated=   1
      ScrollBars      =   0
      MergeCells      =   1
      AllowUserResizing=   3
      BorderStyle     =   0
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).TextStyleBand=   0
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridOAProd 
      Height          =   4575
      Left            =   11760
      TabIndex        =   1
      Top             =   2040
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   8070
      _Version        =   393216
      BackColor       =   16777152
      RowHeightMin    =   450
      BackColorFixed  =   16777215
      ForeColorFixed  =   16711680
      BackColorSel    =   16744576
      BackColorBkg    =   16777215
      GridColor       =   8388608
      GridColorFixed  =   0
      GridLinesFixed  =   5
      GridLinesUnpopulated=   1
      MergeCells      =   1
      AllowUserResizing=   3
      BorderStyle     =   0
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
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).TextStyleBand=   0
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   4575
      Left            =   1920
      TabIndex        =   9
      Top             =   5160
      Width           =   9495
      _ExtentX        =   16748
      _ExtentY        =   8070
      _Version        =   393216
      BackColor       =   16777152
      RowHeightMin    =   450
      BackColorFixed  =   16777215
      ForeColorFixed  =   16711680
      BackColorSel    =   16744576
      BackColorBkg    =   16777215
      BackColorUnpopulated=   -2147483638
      GridColor       =   8388608
      GridColorFixed  =   0
      GridLinesFixed  =   5
      GridLinesUnpopulated=   1
      MergeCells      =   1
      AllowUserResizing=   3
      BorderStyle     =   0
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
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).TextStyleBand=   0
   End
   Begin VB.Label lblExp 
      AutoSize        =   -1  'True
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
      TabIndex        =   8
      Top             =   0
      Visible         =   0   'False
      Width           =   5895
   End
End
Attribute VB_Name = "FrmDashBoard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mHeight As String, mHeight1 As String

Private Sub CmdMonsales_Click()
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    GridSales.Clear
    GridOA.Clear
    GridOA.Visible = False
    Grid.Visible = False
    GridOAProd.Clear
    Dim mOAType As String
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
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & "  Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & "  Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & "  Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & "  Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & "  Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & "  Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & "  Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & "  Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & "  Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & "  Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & "  Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & "  Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & "  Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & "  Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & "  Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & "  Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & "  Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & "  Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())+ 1  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & "  Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & "  Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())+1  Then Abs(Amt) Else 0 End),0) as Febamt," _
    & "  Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate()) + 1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())+1  Then Abs(Amt) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end  And Type in ('SAL','EXS') And branch='HO'  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0)"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridSales.Cols = 28
    GridSales.Rows = 4
    GridSales.FixedRows = 3
    GridSales.Col = 0
    GridSales.Row = 0
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 11
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontName = "Tahoma"
    GridSales.CellFontUnderline = True
    GridSales.ColWidth(0) = 1600
    GridSales.RowHeight(0) = 300
    GridSales.GridLinesFixed = flexGridDots
    
    GridSales.Width = frmmain.Width - 600
        
    Dim i As Integer
    
    
    For i = 1 To 3
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    
    GridSales.TextMatrix(1, 1) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 2) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 3) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 4) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 5) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 6) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 7) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 8) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 9) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 10) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 11) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 12) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 13) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 14) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 15) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 16) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 17) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 18) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 19) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 20) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 21) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 22) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 23) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 24) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 25) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 26) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 27) = "CURRENT YEAR"
    GridSales.Col = 2
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    
    
    
    GridSales.TextMatrix(2, 2) = "Total"
    GridSales.TextMatrix(2, 3) = "Total"
    
    GridSales.Col = 2
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(2) = True
    
    GridSales.TextMatrix(3, 2) = "Qty"
    GridSales.TextMatrix(3, 3) = "Value"
    
    
    GridSales.TextMatrix(2, 4) = "April"
    GridSales.TextMatrix(2, 5) = "April"
    
    GridSales.Col = 4
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(2) = True
    
    GridSales.TextMatrix(3, 4) = "Qty"
    GridSales.TextMatrix(3, 5) = "Value"
    
    
    GridSales.TextMatrix(2, 6) = "May"
    GridSales.TextMatrix(2, 7) = "May"
    
    GridSales.Col = 6
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 8) = "June"
    GridSales.TextMatrix(2, 9) = "June"
    
    GridSales.Col = 8
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 10) = "July"
    GridSales.TextMatrix(2, 11) = "July"
    
    GridSales.Col = 10
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 12) = "August"
    GridSales.TextMatrix(2, 13) = "August"
    
    GridSales.Col = 12
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 14) = "September"
    GridSales.TextMatrix(2, 15) = "September"
    
    GridSales.Col = 14
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 16) = "October"
    GridSales.TextMatrix(2, 17) = "October"
    
    GridSales.Col = 16
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 18) = "November"
    GridSales.TextMatrix(2, 19) = "November"
    
    GridSales.Col = 18
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 20) = "December"
    GridSales.TextMatrix(2, 21) = "December"
    
    GridSales.Col = 20
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 22) = "January"
    GridSales.TextMatrix(2, 23) = "January"
    
    GridSales.Col = 22
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 24) = "February"
    GridSales.TextMatrix(2, 25) = "February"
    
    GridSales.Col = 24
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 26) = "March"
    GridSales.TextMatrix(2, 27) = "March"
    
    GridSales.Col = 26
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    
    
    GridSales.TextMatrix(3, 6) = "Qty"
    GridSales.TextMatrix(3, 7) = "Value"
    GridSales.TextMatrix(3, 8) = "Qty"
    GridSales.TextMatrix(3, 9) = "Value"
    GridSales.TextMatrix(3, 10) = "Qty"
    GridSales.TextMatrix(3, 11) = "Value"
    GridSales.TextMatrix(3, 12) = "Qty"
    GridSales.TextMatrix(3, 13) = "Value"
    GridSales.TextMatrix(3, 14) = "Qty"
    GridSales.TextMatrix(3, 15) = "Value"
    GridSales.TextMatrix(3, 16) = "Qty"
    GridSales.TextMatrix(3, 17) = "Value"
    GridSales.TextMatrix(3, 18) = "Qty"
    GridSales.TextMatrix(3, 19) = "Value"
    GridSales.TextMatrix(3, 20) = "Qty"
    GridSales.TextMatrix(3, 21) = "Value"
    GridSales.TextMatrix(3, 22) = "Qty"
    GridSales.TextMatrix(3, 23) = "Value"
    GridSales.TextMatrix(3, 24) = "Qty"
    GridSales.TextMatrix(3, 25) = "Value"
    GridSales.TextMatrix(3, 26) = "Qty"
    GridSales.TextMatrix(3, 27) = "Value"
    
    For i = 1 To GridSales.Cols - 1
        GridSales.Col = i
        GridSales.Row = 2
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 8
        GridSales.CellForeColor = vbBlack
        GridSales.CellBackColor = &HFFFFC0
    Next
    
    
    
    For i = 1 To GridSales.Cols - 1
        GridSales.Col = i
        GridSales.Row = 3
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 8
        GridSales.CellForeColor = vbBlack
        GridSales.CellBackColor = &HFFFFC0
    Next
    
    GridSales.Rows = GridSales.Rows + 1
    'GridSales.BorderStyle = flexBorderSingle
    
    GridSales.Col = 0
    GridSales.Row = 3
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 10
    GridSales.CellForeColor = vbBlack
   
    GridSales.FixedRows = 2
    GridSales.GridLinesFixed = flexGridNone
     
    GridSales.Rows = 6
    GridSales.TextMatrix(4, 1) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 2) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 3) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 4) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 5) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 6) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 7) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 8) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 9) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 10) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 11) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 12) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 13) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 14) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 15) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 16) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 17) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 18) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 19) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 20) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 21) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 22) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 23) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 24) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 25) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 26) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 27) = "EXPOERT & DOMESTIC"
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(4) = True
    
    For n = 1 To GridSales.Cols - 1
        GridSales.Row = 4
        GridSales.Col = n
        GridSales.CellForeColor = vbBlack
        GridSales.CellFontBold = True
        GridSales.CellBackColor = vbGreen
        GridSales.CellAlignment = flexAlignCenterTop
    Next
    
    
    
    GridSales.Rows = 6
    i = 5
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(i, 1) = "Total"
            GridSales.Col = 1
            GridSales.Row = i
            GridSales.CellFontBold = True
                GridSales.CellBackColor = &HC0C0C0
            
            For n = 2 To GridSales.Cols - 1
                GridSales.TextMatrix(i, n) = IIf(IsNull(mRs.Fields(n - 1)) = True, 0, mRs.Fields(n - 1))
                GridSales.Col = n
                GridSales.Row = i
                GridSales.CellFontBold = True
                GridSales.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            GridSales.Rows = GridSales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
      mStr = " Select Code ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())+ 1  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())+1  Then Abs(Amt) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate()) + 1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())+1  Then Abs(Amt) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end  And Type in ('SAL','EXS') And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and branch='HO'   And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0) group By Code Order By Code"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(i, 1) = mRs.Fields(0)
            GridSales.TextMatrix(i, 2) = mRs.Fields(1)
            GridSales.TextMatrix(i, 3) = mRs.Fields(2)
            GridSales.TextMatrix(i, 4) = mRs.Fields(3)
            GridSales.TextMatrix(i, 5) = mRs.Fields(4)
            GridSales.TextMatrix(i, 6) = mRs.Fields(5)
            GridSales.TextMatrix(i, 7) = mRs.Fields(6)
            GridSales.TextMatrix(i, 8) = mRs.Fields(7)
            GridSales.TextMatrix(i, 9) = mRs.Fields(8)
            GridSales.TextMatrix(i, 10) = mRs.Fields(9)
            GridSales.TextMatrix(i, 11) = mRs.Fields(10)
            GridSales.TextMatrix(i, 12) = mRs.Fields(11)
            GridSales.TextMatrix(i, 13) = mRs.Fields(12)
            GridSales.TextMatrix(i, 14) = mRs.Fields(13)
            GridSales.TextMatrix(i, 15) = mRs.Fields(14)
            GridSales.TextMatrix(i, 16) = mRs.Fields(15)
            GridSales.TextMatrix(i, 17) = mRs.Fields(16)
            GridSales.TextMatrix(i, 18) = mRs.Fields(17)
            GridSales.TextMatrix(i, 19) = mRs.Fields(18)
            GridSales.TextMatrix(i, 20) = mRs.Fields(19)
            GridSales.TextMatrix(i, 21) = mRs.Fields(20)
            GridSales.TextMatrix(i, 22) = mRs.Fields(21)
            GridSales.TextMatrix(i, 23) = mRs.Fields(22)
            GridSales.TextMatrix(i, 24) = mRs.Fields(23)
            GridSales.TextMatrix(i, 25) = mRs.Fields(24)
            GridSales.TextMatrix(i, 26) = mRs.Fields(25)
            GridSales.TextMatrix(i, 27) = mRs.Fields(26)
            
            i = i + 1
            GridSales.Rows = GridSales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    
    
    
   
    For i = 1 To GridSales.Rows - 1
        
        For n = 1 To GridSales.Cols - 1
            GridSales.ColWidth(n) = 1200
            If i > 5 Then
            GridSales.Row = i
            GridSales.Col = n
            GridSales.CellBackColor = vbWhite
            End If
        Next
    Next
    
    For i = 1 To GridSales.Cols - 1
        GridSales.ColWidth(i) = TextWidth(GridSales.TextMatrix(5, i)) + 500
    Next
    
    
'     mStr = " Select 'Total' ," _
'     & " Round(Sum((TotQty)),0) as Qty,Round(Sum(amt1),0) as Amt, " _
'     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as AprTot, " _
'     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Apramt," _
'    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(TotQty) Else 0 End),0) as MayTot," _
'    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Mayamt," _
'    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as JunTot," _
'    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Junamt," _
'    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as JulyTot," _
'    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate()) -1  Then Abs(Amt1) Else 0 End),0) as Julyamt," _
'    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as AugTot," _
'    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Augamt," _
'    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as SepTot," _
'    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Sepamt," _
'    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(totQty) Else 0 End),0) as OctTot," _
'    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(amt1) Else 0 End),0) as Octamt," _
'    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(totqty) Else 0 End),0) as NovTot," _
'    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Novamt," _
'    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(totQty) Else 0 End),0) as DecTot," _
'    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Decamt," _
'    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(totQty) Else 0 End),0) as JanTot," _
'    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(amt1) Else 0 End),0) as Janamt," _
'    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(totQty) Else 0 End),0) as FebTot," _
'    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(amt1) Else 0 End),0) as Febamt," _
'    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate()) Then Abs(totQty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())   Then Abs(amt1) Else 0 End),0) as Maramt     from Sales  Where Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end And Type in ('SAL','EXS') And Branch='HO'"
    
      mStr = " Select 'TOTAL' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())   Then Abs(Amt) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end  And Branch ='HO' And Type in ('SAL','EXS')  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end   And Type in ('SAL','EXS') And TotQty<>0)"
    
    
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
    'GridOAProd.BorderStyle = flexBorderSingle
    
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
'    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
'
'    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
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
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())   Then Abs(Amt) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end  And Branch ='HO' And Type in ('SAL','EXS') And code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '0010104' + case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())) else convert(varchar(4),YEAR(GETDATE())-1)  end   And Type in ('SAL','EXS') And TotQty<>0) group By Code Order By code "
    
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
    
    
'    For i = 1 To GridOAProd.Cols - 1
'        GridOAProd.ColWidth(i) = TextWidth(GridOAProd.TextMatrix(5, i)) + 500
'    Next
    
    
    
    
    
    'till current month sales last year
    
    
'       mStr = " Select 'Total' ," _
'     & " Round(Sum((TotQty)),0) as Qty,Round(Sum(amt1),0) as Amt, " _
'     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as AprTot, " _
'     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Apramt," _
'    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(TotQty) Else 0 End),0) as MayTot," _
'    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Mayamt," _
'    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as JunTot," _
'    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Junamt," _
'    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as JulyTot," _
'    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate()) -1  Then Abs(Amt1) Else 0 End),0) as Julyamt," _
'    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as AugTot," _
'    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Augamt," _
'    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(TotQty) Else 0 End),0) as SepTot," _
'    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Sepamt," _
'    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(totQty) Else 0 End),0) as OctTot," _
'    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(amt1) Else 0 End),0) as Octamt," _
'    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(totqty) Else 0 End),0) as NovTot," _
'    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Novamt," _
'    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(totQty) Else 0 End),0) as DecTot," _
'    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt1) Else 0 End),0) as Decamt," _
'    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(totQty) Else 0 End),0) as JanTot," _
'    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(amt1) Else 0 End),0) as Janamt," _
'    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(totQty) Else 0 End),0) as FebTot," _
'    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(amt1) Else 0 End),0) as Febamt," _
'    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate()) Then Abs(totQty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())   Then Abs(amt1) Else 0 End),0) as Maramt     from Sales  Where Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end And Type in ('SAL','EXS') And month(Docdate) <= month(Getdate())  "
    
      mStr = " Select 'TOTAL' ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())   Then Abs(Amt) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end  And Type in ('SAL','EXS') And Branch = 'HO'  And month(Docdate) <= month(Getdate())  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end   And Type in ('SAL','EXS') And TotQty<>0) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    Grid.Cols = 28
    Grid.Rows = 4
    Grid.FixedRows = 3
    Grid.Col = 0
    Grid.Row = 0
    Grid.CellFontBold = True
    Grid.CellFontSize = 11
    Grid.CellForeColor = vbBlack
    Grid.CellFontName = "Tahoma"
    Grid.CellFontUnderline = True
    Grid.ColWidth(0) = 1500
    Grid.RowHeight(0) = 450
    Grid.GridLinesFixed = flexGridDots
    
    Grid.Width = frmmain.Width - 600
        
   ' Dim i As Integer
    
    
    For i = 1 To 3
        Grid.Col = i
        Grid.Row = 1
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 9
    Next
    
    Grid.TextMatrix(1, 1) = "Previous Year"
    Grid.TextMatrix(1, 2) = "Previous Year"
    Grid.TextMatrix(1, 3) = "Previous Year"
    Grid.TextMatrix(1, 4) = "Previous Year"
    Grid.TextMatrix(1, 5) = "Previous Year"
    Grid.TextMatrix(1, 6) = "Previous Year"
    Grid.TextMatrix(1, 7) = "Previous Year"
    Grid.TextMatrix(1, 8) = "Previous Year"
    Grid.TextMatrix(1, 9) = "Previous Year"
    Grid.TextMatrix(1, 10) = "Previous Year"
    Grid.TextMatrix(1, 11) = "Previous Year"
    Grid.TextMatrix(1, 12) = "Previous Year"
    Grid.TextMatrix(1, 13) = "Previous Year"
    Grid.TextMatrix(1, 14) = "Previous Year"
    Grid.TextMatrix(1, 15) = "Previous Year"
    Grid.TextMatrix(1, 16) = "Previous Year"
    Grid.TextMatrix(1, 17) = "Previous Year"
    Grid.TextMatrix(1, 18) = "Previous Year"
    Grid.TextMatrix(1, 19) = "Previous Year"
    Grid.TextMatrix(1, 20) = "Previous Year"
    Grid.TextMatrix(1, 21) = "Previous Year"
    Grid.TextMatrix(1, 22) = "Previous Year"
    Grid.TextMatrix(1, 23) = "Previous Year"
    Grid.TextMatrix(1, 24) = "Previous Year"
    Grid.TextMatrix(1, 25) = "Previous Year"
    Grid.TextMatrix(1, 26) = "Previous Year"
    Grid.TextMatrix(1, 27) = "Previous Year"
    Grid.Col = 2
    Grid.Row = 1
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(1) = True
    
    
    
    Grid.TextMatrix(2, 2) = "Total"
    Grid.TextMatrix(2, 3) = "Total"
    
    Grid.Col = 2
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(2) = True
    
    Grid.TextMatrix(3, 2) = "Qty"
    Grid.TextMatrix(3, 3) = "Value"
    
    
    Grid.TextMatrix(2, 4) = "April"
    Grid.TextMatrix(2, 5) = "April"
    
    Grid.Col = 4
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(2) = True
    
    Grid.TextMatrix(3, 4) = "Qty"
    Grid.TextMatrix(3, 5) = "Value"
    
    
    Grid.TextMatrix(2, 6) = "May"
    Grid.TextMatrix(2, 7) = "May"
    
    Grid.Col = 6
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 8) = "June"
    Grid.TextMatrix(2, 9) = "June"
    
    Grid.Col = 8
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 10) = "July"
    Grid.TextMatrix(2, 11) = "July"
    
    Grid.Col = 10
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 12) = "August"
    Grid.TextMatrix(2, 13) = "August"
    
    Grid.Col = 12
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 14) = "September"
    Grid.TextMatrix(2, 15) = "September"
    
    Grid.Col = 14
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 16) = "October"
    Grid.TextMatrix(2, 17) = "October"
    
    Grid.Col = 16
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 18) = "November"
    Grid.TextMatrix(2, 19) = "November"
    
    Grid.Col = 18
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 20) = "December"
    Grid.TextMatrix(2, 21) = "December"
    
    Grid.Col = 20
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 22) = "January"
    Grid.TextMatrix(2, 23) = "January"
    
    Grid.Col = 22
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 24) = "February"
    Grid.TextMatrix(2, 25) = "February"
    
    Grid.Col = 24
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    Grid.TextMatrix(2, 26) = "March"
    Grid.TextMatrix(2, 27) = "March"
    
    Grid.Col = 26
    Grid.Row = 2
    Grid.CellForeColor = vbBlack
    Grid.CellFontBold = True
    
    
    Grid.TextMatrix(3, 6) = "Qty"
    Grid.TextMatrix(3, 7) = "Value"
    Grid.TextMatrix(3, 8) = "Qty"
    Grid.TextMatrix(3, 9) = "Value"
    Grid.TextMatrix(3, 10) = "Qty"
    Grid.TextMatrix(3, 11) = "Value"
    Grid.TextMatrix(3, 12) = "Qty"
    Grid.TextMatrix(3, 13) = "Value"
    Grid.TextMatrix(3, 14) = "Qty"
    Grid.TextMatrix(3, 15) = "Value"
    Grid.TextMatrix(3, 16) = "Qty"
    Grid.TextMatrix(3, 17) = "Value"
    Grid.TextMatrix(3, 18) = "Qty"
    Grid.TextMatrix(3, 19) = "Value"
    Grid.TextMatrix(3, 20) = "Qty"
    Grid.TextMatrix(3, 21) = "Value"
    Grid.TextMatrix(3, 22) = "Qty"
    Grid.TextMatrix(3, 23) = "Value"
    Grid.TextMatrix(3, 24) = "Qty"
    Grid.TextMatrix(3, 25) = "Value"
    Grid.TextMatrix(3, 26) = "Qty"
    Grid.TextMatrix(3, 27) = "Value"
    
    For i = 1 To Grid.Cols - 1
        Grid.Col = i
        Grid.Row = 2
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 8
        Grid.CellForeColor = vbBlack
        Grid.CellBackColor = &HFFFFC0
    Next
    
    
    
    For i = 1 To Grid.Cols - 1
        Grid.Col = i
        Grid.Row = 3
        Grid.CellAlignment = flexAlignCenterTop
        Grid.CellFontBold = True
        Grid.CellFontSize = 8
        Grid.CellForeColor = vbBlack
        Grid.CellBackColor = &HFFFFC0
    Next
    
    Grid.Rows = Grid.Rows + 1
    'Grid.BorderStyle = flexBorderSingle
    
    Grid.Col = 0
    Grid.Row = 3
    Grid.CellFontBold = True
    Grid.CellFontSize = 10
    Grid.CellForeColor = vbBlack
   
    Grid.FixedRows = 2
    Grid.GridLinesFixed = flexGridNone
     
    Grid.Rows = 6
    Grid.TextMatrix(4, 1) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 2) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 3) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 4) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 5) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 6) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 7) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 8) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 9) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 10) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 11) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 12) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 13) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 14) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 15) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 16) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 17) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 18) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 19) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 20) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 21) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 22) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 23) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 24) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 25) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 26) = "EXPOERT & DOMESTIC"
    Grid.TextMatrix(4, 27) = "EXPOERT & DOMESTIC"
    Grid.MergeCells = flexMergeFree
    Grid.MergeRow(4) = True
    
    For n = 1 To Grid.Cols - 1
        Grid.Row = 4
        Grid.Col = n
        Grid.CellForeColor = vbBlack
        Grid.CellFontBold = True
        Grid.CellBackColor = vbGreen
        Grid.CellAlignment = flexAlignCenterTop
    Next
    
    
    
    Grid.Rows = 6
    i = 5
'    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
'
'    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Grid.TextMatrix(i, 1) = "Total"
            Grid.Col = 1
            Grid.Row = i
            Grid.CellFontBold = True
                Grid.CellBackColor = &HC0C0C0
            For n = 2 To Grid.Cols - 1
             If IsNull(mRs.Fields(n - 1)) = True Then
                Grid.TextMatrix(i, n) = 0
             Else
                Grid.TextMatrix(i, n) = mRs.Fields(n - 1)
            End If
                Grid.Col = n
                Grid.Row = i
                Grid.CellFontBold = True
                Grid.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            Grid.Rows = Grid.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
      mStr = " Select Code ," _
     & " Round(Sum((case When Qtyexc=0 then Abs(Qty) else QtyExc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Amt) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())   Then Abs(Amt) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())   Then Abs(case When Qtyexc=0 then Abs(Qty) else QtyExc End) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())  Then Abs(Amt) Else 0 End),0) as Maramt     from Stock  Where Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end  And Type in ('SAL','EXS') And code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and  Branch = 'HO'  And month(Docdate) <= month(Getdate())  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode =  '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE()))      else convert(varchar(4),YEAR(GETDATE())-1)  end  And Type in ('SAL','EXS') And TotQty<>0) group By Code Order By code "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Grid.TextMatrix(i, 1) = mRs.Fields(0)
            Grid.TextMatrix(i, 2) = mRs.Fields(1)
            Grid.TextMatrix(i, 3) = mRs.Fields(2)
            Grid.TextMatrix(i, 4) = mRs.Fields(3)
            Grid.TextMatrix(i, 5) = mRs.Fields(4)
            Grid.TextMatrix(i, 6) = mRs.Fields(5)
            Grid.TextMatrix(i, 7) = mRs.Fields(6)
            Grid.TextMatrix(i, 8) = mRs.Fields(7)
            Grid.TextMatrix(i, 9) = mRs.Fields(8)
            Grid.TextMatrix(i, 10) = mRs.Fields(9)
            Grid.TextMatrix(i, 11) = mRs.Fields(10)
            Grid.TextMatrix(i, 12) = mRs.Fields(11)
            Grid.TextMatrix(i, 13) = mRs.Fields(12)
            Grid.TextMatrix(i, 14) = mRs.Fields(13)
            Grid.TextMatrix(i, 15) = mRs.Fields(14)
            Grid.TextMatrix(i, 16) = mRs.Fields(15)
            Grid.TextMatrix(i, 17) = mRs.Fields(16)
            Grid.TextMatrix(i, 18) = mRs.Fields(17)
            Grid.TextMatrix(i, 19) = mRs.Fields(18)
            Grid.TextMatrix(i, 20) = mRs.Fields(19)
            Grid.TextMatrix(i, 21) = mRs.Fields(20)
            Grid.TextMatrix(i, 22) = mRs.Fields(21)
            Grid.TextMatrix(i, 23) = mRs.Fields(22)
            Grid.TextMatrix(i, 24) = mRs.Fields(23)
            Grid.TextMatrix(i, 25) = mRs.Fields(24)
            Grid.TextMatrix(i, 26) = mRs.Fields(25)
            Grid.TextMatrix(i, 27) = mRs.Fields(26)
            
            i = i + 1
            Grid.Rows = Grid.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    
    
    
   
    For i = 1 To Grid.Rows - 1
        For n = 1 To Grid.Cols - 1
            Grid.ColWidth(n) = 1300
            If i > 5 Then
            Grid.Row = i
            Grid.Col = n
            Grid.CellBackColor = vbWhite
            End If
        Next
    Next
    
'    For i = 1 To Grid.Cols - 1
'        Grid.ColWidth(i) = TextWidth(Grid.TextMatrix(5, i)) + 500
'    Next
  
    
    
    GridOAProd.Rows = GridOAProd.Rows - 1
    GridSales.Top = 0
    GridSales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    Grid.ColWidth(0) = 0
    GridSales.ScrollBars = flexScrollBarBoth
    Grid.ScrollBars = flexScrollBarBoth
    GridOAProd.ScrollBars = flexScrollBarBoth
    
    GridSales.Left = CmdOABook.Width + 500
    GridOA.Visible = False
    GridSales.Height = GridSales.Rows * 450
    GridOAProd.Top = GridSales.Height - 500
    GridOAProd.Height = GridOA.Rows * 450
    GridSales.Rows = GridSales.Rows - 1
    GridOAProd.Left = GridSales.Left
    Grid.Left = GridOAProd.Left
    GridOAProd.Visible = True
    GridSales.Visible = True
    GridOAProd.Top = GridSales.Height
    Grid.Visible = False
    Grid.Top = GridSales.Height + GridOAProd.Height + 500
    GridOAProd.Height = GridOAProd.Rows * 500
    GridOAProd.Width = GridSales.Width
    Grid.Width = GridSales.Width
    GridOAProd.Left = 100
End Sub
Private Sub CmdOABook_Click()
    Grid.Visible = False
    GridOA.Visible = True
    GridSales.ScrollBars = flexScrollBarNone
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    Dim n As Integer, m As Integer
    mYearCode = GetYearCode(Now)
    'PicPurch.Visible = False
    'picSales.Visible = True
    GridSales.Clear
    GridOA.Clear
    GridOAProd.Clear
    Dim mOAType As String
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
    
    mStr = " Select " _
    & " Round(isnull(Sum(Qty),0),0) as Qty,Round(isnull(Sum(isnull(Ordersstk.Qty,0)*isnull(Rate,0)),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then isnull(Abs(Qty),0) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then isnull(Abs(Qty*rate),0) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Branch = 'Ho' And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0 And Subtype = 'OS' And Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridSales.Cols = 6
    GridSales.Rows = 4
    GridSales.FixedRows = 3
    GridSales.Col = 0
    GridSales.Row = 0
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 11
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontName = "Tahoma"
    GridSales.CellFontUnderline = True
    GridSales.ColWidth(0) = 1600
    GridSales.RowHeight(0) = 450
    GridSales.GridLinesFixed = flexGridDots
    GridSales.Width = frmmain.Width - 600
    
    'GridSales.Top = picSales.Top - 1000
    Dim i As Integer
    For i = 1 To 3
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    
    GridSales.TextMatrix(1, 2) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 3) = "CURRENT YEAR"
    'GridSales.TextMatrix(1, 4) = "CURRENT YEAR"
    'GridSales.TextMatrix(1, 5) = "CURRENT YEAR"
    GridSales.Col = 2
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    
    GridSales.TextMatrix(2, 1) = " "
    GridSales.TextMatrix(2, 2) = "Qty"
    GridSales.TextMatrix(2, 3) = "Value"
    
    GridSales.TextMatrix(2, 4) = "Qty"
    GridSales.TextMatrix(2, 5) = "Value"
    
    'GridSales.TextMatrix(1, 6) = "CURRENT MONTH"
    'GridSales.TextMatrix(1, 7) = "CURRENT MONTH"
    GridSales.TextMatrix(1, 4) = "CURRENT MONTH"
    GridSales.TextMatrix(1, 5) = "CURRENT MONTH"
    GridSales.Col = 4
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    For i = 3 To 4
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    For i = 1 To GridSales.Cols - 1
        GridSales.Col = i
        GridSales.Row = 2
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 8
        GridSales.CellForeColor = vbBlack
    Next
    GridSales.Rows = GridSales.Rows + 1
    GridSales.TextMatrix(1, 0) = "Order Booking"
    GridSales.Col = 0
    GridSales.Row = 3
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 10
    GridSales.CellForeColor = vbBlack
    GridSales.FixedRows = 1
    GridSales.GridLinesFixed = flexGridNone
    'GridSales.Rows = GridSales.Rows + 1
    i = 4
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(i, 1) = "Total"
            GridSales.TextMatrix(i, 2) = mRs.Fields(0)
            GridSales.TextMatrix(i, 3) = mRs.Fields(1)
            GridSales.TextMatrix(i, 4) = mRs.Fields(2)
            GridSales.TextMatrix(i, 5) = mRs.Fields(3)
            mQty = mQty + mRs.Fields(0)
            mVal = mVal + mRs.Fields(1)
            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
            mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            
            GridSales.Row = i
            GridSales.Col = 1
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            
            GridSales.Row = i
            GridSales.Col = 2
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            GridSales.Row = i
            GridSales.Col = 3
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            GridSales.Row = i
            GridSales.Col = 4
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            GridSales.Row = i
            GridSales.Col = 5
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            i = i + 1
            GridSales.Rows = GridSales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    'GridSales.ColWidth(0) = 0
    'GridSales.FixedRows = 2
    'Dim n As Integer, m As Integer
    For n = 1 To GridSales.Cols - 1
        GridSales.ColWidth(n) = 1700
        m = m + 1300
    Next

    GridSales.Height = GridSales.Rows * 450
    For n = 1 To 4
        GridSales.Col = n
        GridSales.Row = i
        GridSales.CellAlignment = flexAlignRightBottom
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    Dim Y As Integer
    For n = 3 To 3
        For Y = 1 To GridSales.Cols - 1
            GridSales.Col = Y
            GridSales.Row = n
            GridSales.CellBackColor = vbWhite
        Next
    Next
    GridSales.TextMatrix(3, 1) = "EXPORT & DOMESTIC"
    GridSales.TextMatrix(3, 2) = "EXPORT & DOMESTIC"
    GridSales.TextMatrix(3, 3) = "EXPORT & DOMESTIC"
    GridSales.TextMatrix(3, 4) = "EXPORT & DOMESTIC"
    GridSales.TextMatrix(3, 5) = "EXPORT & DOMESTIC"
    GridSales.Col = 1
    GridSales.Row = 3
    GridSales.CellAlignment = flexAlignCenterTop
    GridSales.CellBackColor = vbGreen
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(3) = True
    GridSales.Row = 1
    GridSales.Col = 1
    GridSales.CellBackColor = &HC0FFC0
    GridSales.CellFontBold = True
    GridSales.Rows = GridSales.Rows - 1
    mYearCode = GetYearCode(Now)
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
    GridOAProd.Cols = 8
    GridOAProd.Rows = 4
    GridOAProd.Width = frmmain.Width - 600
    For i = 1 To 5
        GridOAProd.Col = i
        GridOAProd.Row = 1
        GridOAProd.CellBackColor = vbWhite
    Next
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 2
        GridOAProd.CellForeColor = vbBlack
    Next
    GridOAProd.Rows = GridOAProd.Rows + 1
    GridOAProd.FixedRows = 1
    GridOAProd.GridLinesFixed = flexGridNone
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + ")) And  Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And Branch = 'HO'   Group By Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    i = 3
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 6
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOAProd.TextMatrix(1, 1) = "SSPS"
                GridOAProd.TextMatrix(1, 2) = mRs.Fields(1)
                GridOAProd.TextMatrix(1, 3) = mRs.Fields(2)
                GridOAProd.TextMatrix(1, 4) = mRs.Fields(3)
                GridOAProd.TextMatrix(1, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOAProd.TextMatrix(2, 1) = "SSTS & SSUS"
                GridOAProd.TextMatrix(2, 2) = Val(GridOAProd.TextMatrix(2, 2)) + Val(mRs.Fields(1))
                GridOAProd.TextMatrix(2, 3) = Val(GridOAProd.TextMatrix(2, 3)) + mRs.Fields(2)
                GridOAProd.TextMatrix(2, 4) = Val(GridOAProd.TextMatrix(2, 4)) + mRs.Fields(3)
                GridOAProd.TextMatrix(2, 5) = Val(GridOAProd.TextMatrix(2, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridOAProd.TextMatrix(3, 1) = "SSBS"
                GridOAProd.TextMatrix(3, 2) = Val(GridOAProd.TextMatrix(3, 2)) + Val(mRs.Fields(1))
                GridOAProd.TextMatrix(3, 3) = Val(GridOAProd.TextMatrix(3, 3)) + mRs.Fields(2)
                GridOAProd.TextMatrix(3, 4) = Val(GridOAProd.TextMatrix(3, 4)) + mRs.Fields(3)
                GridOAProd.TextMatrix(3, 5) = Val(GridOAProd.TextMatrix(3, 5)) + mRs.Fields(4)
            End If
            
            GridOAProd.Col = 1
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 2
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 3
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 4
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 5
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    m = 0
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    GridOAProd.Height = GridOAProd.Rows * 500
    
    mOAType = ReadFile1(App.Path + "\TfatOAType40.inf")
    
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
        
    
    
    'i = 3
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
    GridOAProd.Rows = 13
    i = 4
    For i = 1 To 5
        GridOAProd.Col = i
        GridOAProd.Row = 4
        '&H00C0FFC0&
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
        'GridOAProd.CellBackColor = &HC0FFC0
    Next
    i = 5
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(5, 1) = "40"
                GridOAProd.TextMatrix(5, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(5, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(5, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(5, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    '41
     mOAType = ReadFile1(App.Path + "\TfatOAType41.inf")
    
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
        
    
    
    'i = 3
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 12
    i = 6
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "41"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
   
  '42
     mOAType = ReadFile1(App.Path + "\TfatOAType42.inf")
    
    mStr = " Select '' ," _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
        
    
    
    'i = 3
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 12
    i = 7
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "42"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
  '43
     mOAType = ReadFile1(App.Path + "\TfatOAType43.inf")
    
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
        
    
    
    'i = 3
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 12
    i = 8
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "43"
                GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
                GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
                GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
                GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    '44
    mOAType = ReadFile1(App.Path + "\TfatOAType44.inf")
    
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
                
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 12
    i = 9
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "44"
                GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
                GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
                GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
                GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    
    '45
    mOAType = ReadFile1(App.Path + "\TfatOAType45.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    GridOAProd.Rows = 14
    i = 10
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "45"
                GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
                GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
                GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
                GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
    End If
    mRs.Close
   
    
    '46
    mOAType = ReadFile1(App.Path + "\TfatOAType46.inf")
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    GridOAProd.Rows = 13
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "46"
                GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
                GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
                GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
                GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
    End If
    mRs.Close
  
    
    'Srinox
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
    
    mStr = " Select '' ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot,isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And  Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And Party = '079114319'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
                
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 13
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "Srinox"
                GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
                GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
                GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
                GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
    End If
    mRs.Close
     
    '32
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
     If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If

    mStr = " Select Ordersstk.xOd ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt," _
    & " isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot, " _
    & " isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt into TmpTableOD from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By xOd "
    
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select ' ',Sum(Qty) as Qty,Sum(AMt) as Amt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=32.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
                
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 15
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "32 and Below"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    'end 32
    
    '61
    'mOAtype = ReadFile1(App.Path + "\TfatOAType.inf")
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
     If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If

    mStr = " Select Ordersstk.xOd ," _
    & " isnull(Round(Sum((Qty)),0),0) as Qty,isnull(Round(Sum(Ordersstk.Qty*Rate),0),0) as Amt," _
    & " isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0),0) as CurrmonthTot, " _
    & " isnull(Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0),0) as CurrMonamt into TmpTableOD from Ordersstk  Where Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) " _
    & " And Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By xOd "
    
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select ' ',Sum(Qty) as Qty,Sum(AMt) as Amt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=61.00"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
                
    i = 14
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "61 and Below"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
    End If
    mRs.Close
  
    'end 61
    'GridOAProd.Rows = 16
    m = 0
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    GridOAProd.Width = m
    GridSales.Width = GridOAProd.Width
    
    GridOAProd.Height = GridOAProd.Rows * 500
    
    
    
    
    GridOAProd.Cols = 6
    
    'EXPORT OA
    
    mOAType = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    
    GridSales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    GridSales.Left = 100
    GridOAProd.Left = 100
    
    
    GridOA.Cols = 8
    GridOA.Rows = 4
    'GridOA.FixedRows = 1
   ' GridOA.TextMatrix(0, 1) = "Export OA"
    GridOA.Col = 0
    GridOA.Row = 0
    GridOA.CellFontBold = True
    GridOA.CellFontSize = 11
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontName = "Tahoma"
    GridOA.CellFontUnderline = True
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 300
    GridOA.GridLinesFixed = flexGridDots
    
    'GridOA.Width = frmmain.Width - 600
    GridOA.Width = GridOAProd.Width
    GridOA.Left = GridOAProd.Width
    GridOA.Top = GridOAProd.Top
    GridOA.Cols = GridOAProd.Cols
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
    GridOA.TextMatrix(2, 2) = "Qty"
    GridOA.TextMatrix(2, 3) = "Value"
    
    GridOA.TextMatrix(1, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 5) = "CURRENT MONTH"
    
    GridOA.TextMatrix(2, 4) = "Qty"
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
    'GridOA.MergeCells = flexMergeFree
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
   ' GridOA.GridLinesFixed = flexGridNone
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And Branch = 'HO'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 300
    GridOA.GridLinesFixed = flexGridNone
    
    GridOA.Width = frmmain.Width - 600
        
    GridOA.Rows = 8
    GridOA.Rows = 24
    GridOA.Top = GridSales.Top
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
            'mQty = mQty + mRs.Fields(0)
            'mVal = mVal + mRs.Fields(1)
            'mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
            'mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO' Group by code "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    For i = 5 To 15
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = i
            GridOA.CellBackColor = vbWhite
        Next
    Next
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOA.TextMatrix(5, 1) = "SSPS"
                GridOA.TextMatrix(5, 2) = mRs.Fields(1)
                GridOA.TextMatrix(5, 3) = mRs.Fields(2)
                GridOA.TextMatrix(5, 4) = mRs.Fields(3)
                GridOA.TextMatrix(5, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOA.TextMatrix(6, 1) = "SSTS & SSUS"
                GridOA.TextMatrix(6, 2) = Val(GridOA.TextMatrix(6, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(6, 3) = Val(GridOA.TextMatrix(6, 3)) + mRs.Fields(2)
                GridOA.TextMatrix(6, 4) = Val(GridOA.TextMatrix(6, 4)) + mRs.Fields(3)
                GridOA.TextMatrix(6, 5) = Val(GridOA.TextMatrix(6, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridOA.TextMatrix(7, 1) = "SSBS"
                GridOA.TextMatrix(7, 2) = Val(GridOA.TextMatrix(7, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(7, 3) = Val(GridOA.TextMatrix(7, 3)) + mRs.Fields(2)
                GridOA.TextMatrix(7, 4) = Val(GridOA.TextMatrix(7, 4)) + mRs.Fields(3)
                GridOA.TextMatrix(7, 5) = Val(GridOA.TextMatrix(7, 5)) + mRs.Fields(4)
            End If
    
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    '40 export
    'GridOA.TextMatrix(8, 1) = "40"
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp40.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + ")) And   Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And Branch = 'HO'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(9, 1) = "40"
                GridOA.TextMatrix(9, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(9, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(9, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(9, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                'mQty = mQty + mRs.Fields(0)
                'mVal = mVal + mRs.Fields(1)
                'mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
                'mValCurrMonth = mValCurrMonth + mRs.Fields(3)
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp41.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(10, 1) = "41"
                GridOA.TextMatrix(10, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(10, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(10, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(10, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
'                mQty = mQty + mRs.Fields(0)
'                mVal = mVal + mRs.Fields(1)
'                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
'                mValCurrMonth = mValCurrMonth + mRs.Fields(3)
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp42.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')   And Branch = 'HO' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(11, 1) = "42"
                GridOA.TextMatrix(11, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(11, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(11, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(11, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
'                mQty = mQty + mRs.Fields(0)
'                mVal = mVal + mRs.Fields(1)
'                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
'                mValCurrMonth = mValCurrMonth + mRs.Fields(3)
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp43.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(12, 1) = "43"
                GridOA.TextMatrix(12, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(12, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(12, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(12, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                mQty = mQty + IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                mVal = mVal + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                mQtyCurrMonth = mQtyCurrMonth + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                mValCurrMonth = mValCurrMonth + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '44
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp44.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(13, 1) = "44"
                'GridOA.TextMatrix(12, 1) = "43"
                GridOA.TextMatrix(13, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(13, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(13, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(13, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                mQty = mQty + IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                mVal = mVal + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                mQtyCurrMonth = mQtyCurrMonth + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                mValCurrMonth = mValCurrMonth + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    '45
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp45.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(14, 1) = "45"
                GridOA.TextMatrix(14, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(14, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(14, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(14, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp46.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And  Branch = 'HO' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(15, 1) = "46"
                'GridOA.TextMatrix(12, 1) = "43"
                GridOA.TextMatrix(15, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(15, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(15, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(15, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    'Srinox
    mOAType = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and party = '079114319' And  Branch = 'HO' "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(16, 1) = "Srinox "
                GridOA.TextMatrix(16, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(16, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(16, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(16, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    '32
    i = i + 1
    mOAType = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.XOD,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ," _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty, " _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt " _
    & " Into TmpTableOD From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By xOd "
    
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select Sum(Qty) as Qty,Sum(Value) as Value,Sum(CurrmnthQty) as CurrmnthQty, Sum(CurrmnthAmt) as CurrmnthAmt From TmpTableOd  Where isnull(cast(xod as money),0) <=32.00   "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(17, 1) = "32 and Below "
                GridOA.TextMatrix(17, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(17, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(17, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(17, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    i = i + 1
    
    '61
    'mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAtype + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and  isnull(cast(xod as money),0) <=61.00 and ISNUMERIC(xod) =1 And  Branch = 'HO'  And xOd<>'' And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.XOD,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ," _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty, " _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt " _
    & " Into TmpTableOD From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By xOd "
    
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select Sum(Qty) as Qty,Sum(Value) as Value,Sum(CurrmnthQty) as CurrmnthQty, Sum(CurrmnthAmt) as CurrmnthAmt From TmpTableOd  Where isnull(cast(xod as money),0) <=61.00   "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(18, 1) = "61 and Below "
                GridOA.TextMatrix(18, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(18, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(18, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(18, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridOA.TextMatrix(19, 1) = "DOMESTIC "
    GridOA.TextMatrix(19, 2) = "DOMESTIC "
    GridOA.TextMatrix(19, 3) = "DOMESTIC "
    GridOA.TextMatrix(19, 4) = "DOMESTIC "
    GridOA.TextMatrix(19, 5) = "DOMESTIC "
    GridOA.TextMatrix(19, 0) = "-"
    GridOA.MergeRow(19) = True
    'Dim n As Integer
    For n = 1 To 5
        GridOA.Col = n
        GridOA.Row = 19
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    
    mOAType = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    i = i + 1
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(20, 1) = "TOTAL"
            GridOA.Row = 20
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 20
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 20
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 20
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 20
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(20, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(20, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(20, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(20, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    i = i + 1
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO' Group by code "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = 33
    For n = 21 To 24
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = n
            GridOA.CellBackColor = vbWhite
        Next
    Next
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOA.TextMatrix(21, 1) = "SSPS"
                GridOA.TextMatrix(21, 2) = mRs.Fields(1)
                GridOA.TextMatrix(21, 3) = mRs.Fields(2)
                GridOA.TextMatrix(21, 4) = mRs.Fields(3)
                GridOA.TextMatrix(21, 5) = mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOA.TextMatrix(22, 1) = "SSTS & SSUS"
                GridOA.TextMatrix(22, 2) = Val(GridOA.TextMatrix(22, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(22, 3) = Val(GridOA.TextMatrix(22, 3)) + mRs.Fields(2)
                GridOA.TextMatrix(22, 4) = Val(GridOA.TextMatrix(22, 4)) + mRs.Fields(3)
                GridOA.TextMatrix(22, 5) = Val(GridOA.TextMatrix(22, 5)) + mRs.Fields(4)
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridOA.TextMatrix(23, 1) = "SSBS"
                GridOA.TextMatrix(23, 2) = Val(GridOA.TextMatrix(23, 2)) + Val(mRs.Fields(1))
                GridOA.TextMatrix(23, 3) = Val(GridOA.TextMatrix(23, 3)) + mRs.Fields(2)
                GridOA.TextMatrix(23, 4) = Val(GridOA.TextMatrix(23, 4)) + mRs.Fields(3)
                GridOA.TextMatrix(23, 5) = Val(GridOA.TextMatrix(23, 5)) + mRs.Fields(4)
            End If
    
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    i = i + 3
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom40.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + ")) And  Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(24, 1) = "40"
                GridOA.TextMatrix(24, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(24, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(24, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(24, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    '41
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom41.inf")
    i = i + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And Branch = 'HO'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(25, 1) = "41"
                GridOA.TextMatrix(25, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(25, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(25, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(25, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '42
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom42.inf")
    i = i + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And  Branch = 'HO' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(26, 1) = "42"
                GridOA.TextMatrix(26, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(26, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(26, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(26, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '43
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom43.inf")
    i = i + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')  And  Branch = 'HO' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(27, 1) = "43"
                GridOA.TextMatrix(27, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(27, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(27, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(27, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    '44
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom44.inf")
    i = i + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    'GridOA.Rows = 28
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(28, 1) = "44"
                GridOA.TextMatrix(28, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(28, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(28, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(28, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    '45
    GridOA.Rows = GridOA.Rows + 1
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom45.inf")
    i = i + 1
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And  Branch = 'HO'  "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(29, 1) = "45"
                'GridOA.TextMatrix(12, 1) = "43"
                GridOA.TextMatrix(29, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(29, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(29, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(29, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    '46
    i = i + 1
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom46.inf")
    
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And Branch = 'HO' "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.Rows = 36
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(30, 1) = "46"
                GridOA.TextMatrix(30, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(30, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(30, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(30, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    'Srinox
    i = i + 1
    
    mOAType = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And Party  ='079114319' And  Branch = 'HO'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(31, 1) = "Srinox"
                GridOA.TextMatrix(31, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(31, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(31, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(31, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    GridOA.Rows = 38
    
    '32
    i = i + 1
    mOAType = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    
    mStr = "Select Ordersstk.XOD,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ," _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty, " _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt " _
    & " Into TmpTableOD From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By xOd "
    
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select Sum(Qty) as Qty,Sum(Value) as Value,Sum(CurrmnthQty) as CurrmnthQty, Sum(CurrmnthAmt) as CurrmnthAmt From TmpTableOd  Where isnull(cast(xod as money),0) <=32.00   "
    
    'mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAtype + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And    isnull(cast(xod as money),0) <=32.00 and ISNUMERIC(xod) =1 And  Branch = 'HO' And xOd<>'' And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(32, 1) = "32 and Below"
                GridOA.TextMatrix(32, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(32, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(32, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(32, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    '61
    i = i + 1
    mOAType = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    'mStr = "Select Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAtype + "))  And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And    isnull(cast(xod as money),0) <=61.00 and ISNUMERIC(xod) =1 And  Branch = 'HO' And xOd<>'' And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar')"
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.XOD,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ," _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty, " _
    & " Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt " _
    & " Into TmpTableOD From Ordersstk Where Branch='HO' And  Type in (select code from Doctypes where branch = 'HO' And Code+'-'+Name in (" + mOAType + "))   And Cancflag =0 And closeflag =0 And Subtype ='OS' And YearCode='" + mYearCode + "' And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') and  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By xOd "
    
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select Sum(Qty) as Qty,Sum(Value) as Value,Sum(CurrmnthQty) as CurrmnthQty, Sum(CurrmnthAmt) as CurrmnthAmt From TmpTableOd  Where isnull(cast(xod as money),0) <=61.00   "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(33, 1) = "61 and Below"
                GridOA.TextMatrix(33, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(33, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(33, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(33, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridOA.Rows = 34
    GridOA.Width = m
    GridOA.Height = GridOA.Rows * 500
    GridOA.Top = 0
    GridSales.Top = 0
    GridOAProd.Top = GridSales.Height
    GridOA.Left = CmdOABook.Width + 500
    GridOA.ColWidth(0) = 0
    GridSales.Left = GridOA.Width + (CmdOABook.Width * 2)
    GridOAProd.Left = GridOA.Width + (CmdOABook.Width * 2)
    'GridOAProd.Rows = 13
    GridOAProd.Top = GridSales.Height - 950
    GridSales.Height = GridSales.Rows * 450
    GridSales.FixedRows = 1
    
    'GridOA.Top = -1500
     For i = 1 To GridOA.Rows - 1
        GridOA.RowHeight(i) = 300
     Next
     GridOA.Left = GridOA.Left - 300
     GridOA.Width = GridOA.Width + 500
End Sub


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
    
    GridPo.Top = GridINdent.Height
    
    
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
    GridPo.Cols = 10
    GridPo.Rows = 2
    GridPo.FixedRows = 1
    GridPo.ColWidth(0) = 1600
    GridPo.RowHeight(0) = 450
    GridPo.GridLinesFixed = flexGridNone
    
    GridPo.Width = frmmain.Width - 600
    
        
 '   Dim i As Integer
    
    
     
    
    'GridPo.Rows = GridPo.Rows + 1
    
    GridPo.TextMatrix(1, 0) = "Order"
    
    GridPo.Col = 0
    GridPo.Row = 1
    GridPo.CellFontBold = True
    GridPo.CellFontSize = 10
    GridPo.CellForeColor = vbBlack
    GridPo.GridLinesFixed = flexGridNone
    
    
    i = 1
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridPo.TextMatrix(i, 1) = mRs.Fields(0)
            GridPo.TextMatrix(i, 2) = mRs.Fields(1)
            GridPo.TextMatrix(i, 3) = mRs.Fields(2)
            GridPo.TextMatrix(i, 4) = mRs.Fields(3)
            GridPo.TextMatrix(i, 5) = mRs.Fields(4)
            mQty = mQty + mRs.Fields(1)
            mVal = mVal + mRs.Fields(2)
            mPending = mPending + mRs.Fields(3)
            mValPending = mValPending + mRs.Fields(4)
            GridPo.TextMatrix(i, 6) = mRs.Fields(5)
            GridPo.TextMatrix(i, 7) = mRs.Fields(6)
            GridPo.TextMatrix(i, 8) = mRs.Fields(7)
            GridPo.TextMatrix(i, 9) = mRs.Fields(8)
            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(5)
            mValCurrMonth = mValCurrMonth + mRs.Fields(6)
            mPendingCurrMonth = mPendingCurrMonth + mRs.Fields(7)
            mValPendingCurrMonth = mValPendingCurrMonth + mRs.Fields(8)
            
            i = i + 1
            GridPo.Rows = GridPo.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    m = 0
    For n = 1 To GridPo.Cols - 1
        GridPo.ColWidth(n) = 1300
        m = m + 1300
    Next
    
    GridPo.Height = GridPo.Rows * 500
    
    GridPo.TextMatrix(i, 0) = "Total of Order"
    GridPo.Col = 0
    GridPo.Row = i
    GridPo.CellForeColor = vbBlack
    GridPo.TextMatrix(i, 2) = mQty
    GridPo.TextMatrix(i, 3) = mVal
    GridPo.TextMatrix(i, 4) = mPending
    GridPo.TextMatrix(i, 5) = mValPending
    GridPo.TextMatrix(i, 6) = mQtyCurrMonth
    GridPo.TextMatrix(i, 7) = mValCurrMonth
    GridPo.TextMatrix(i, 8) = mPendingCurrMonth
    GridPo.TextMatrix(i, 9) = mValPendingCurrMonth
    For n = 2 To 9
        GridPo.Col = n
        GridPo.Row = i
        GridPo.CellAlignment = flexAlignRightBottom
        GridPo.CellFontBold = True
        GridPo.CellFontSize = 9
    Next
    
    
    GridPo.Top = GridINdent.Height
    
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
    GridPo.ColWidth(1) = 1500
    
    GridGRN.Top = GridPo.Height + GridINdent.Height + 200
    
    
 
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
    GridPo.Cols = 11
    
    'GridPo.TextMatrix(0, 10) = "Average Monthly"
    'GridPo.Col = 10
    'GridPo.Row = 0
    'GridPo.CellFontBold = True
    'GridPo.CellFontSize = 8
    GridPo.ColWidth(10) = 2000
    For i = 1 To GridPo.Rows - 1
        GridPo.TextMatrix(i, 10) = Val(GridPo.TextMatrix(i, 2)) / Val(mT)
        GridPo.Col = 10
        GridPo.Row = i
        If i + 1 = GridPo.Rows Then
            GridPo.CellFontBold = True
        End If
        GridPo.CellBackColor = vbYellow
    Next
        
  
End Sub

Private Sub CmdSales_Click()
    GridOA.Visible = True
    GridSales.Visible = True
    GridSales.ScrollBars = flexScrollBarNone
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
  '  PicPurch.Visible = False
  '  picSales.Visible = True
    GridSales.Clear
    GridOA.Clear
    Grid.Visible = False
    GridOAProd.Clear
    Dim mOAType As String
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('SAL','EXS') And YearCode = '" + mYearCode + "' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0)"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridSales.Cols = 6
    GridSales.Rows = 4
    GridSales.FixedRows = 3
    GridSales.Col = 0
    GridSales.Row = 0
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 11
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontName = "Tahoma"
    GridSales.CellFontUnderline = True
    GridSales.ColWidth(0) = 1600
    GridSales.RowHeight(0) = 450
    GridSales.GridLinesFixed = flexGridDots
    
    GridSales.Width = frmmain.Width - 600
  Dim i As Integer
    For i = 1 To 3
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    
    GridSales.TextMatrix(1, 2) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 3) = "CURRENT YEAR"
    GridSales.Col = 2
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    GridSales.TextMatrix(2, 1) = " "
    GridSales.TextMatrix(2, 2) = "Sales Qty"
    GridSales.TextMatrix(2, 3) = "Value"
    
    GridSales.TextMatrix(2, 4) = "Sales Qty"
    GridSales.TextMatrix(2, 5) = "Value"
    
    GridSales.TextMatrix(1, 4) = "CURRENT MONTH"
    GridSales.TextMatrix(1, 5) = "CURRENT MONTH"
    GridSales.Col = 4
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    For i = 3 To 4
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    
    
    For i = 1 To GridSales.Cols - 1
        GridSales.Col = i
        GridSales.Row = 2
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 8
        GridSales.CellForeColor = vbBlack
    Next
    
    
    GridSales.Rows = GridSales.Rows + 1
    
    GridSales.TextMatrix(1, 0) = "Sales"
    
    GridSales.Col = 0
    GridSales.Row = 3
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 10
    GridSales.CellForeColor = vbBlack
   
    GridSales.FixedRows = 1
    GridSales.GridLinesFixed = flexGridNone
    'GridSales.Rows = GridSales.Rows + 1
    
    i = 4
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(i, 1) = "Total"
            GridSales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridSales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridSales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridSales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            'mQty = mQty + mRs.Fields(0)
            'mVal = mVal + mRs.Fields(1)
            'mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
            'mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            
            GridSales.Row = i
            GridSales.Col = 1
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            
            GridSales.Row = i
            GridSales.Col = 2
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            GridSales.Row = i
            GridSales.Col = 3
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            GridSales.Row = i
            GridSales.Col = 4
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            GridSales.Row = i
            GridSales.Col = 5
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
     
             i = i + 1
            GridSales.Rows = GridSales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    Dim n As Integer, m As Integer
    For n = 1 To GridSales.Cols - 1
        GridSales.ColWidth(n) = 1700
        m = m + 1300
    Next

    GridSales.Height = GridSales.Rows * 450
    For n = 1 To 4
        GridSales.Col = n
        GridSales.Row = i
        GridSales.CellAlignment = flexAlignRightBottom
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    
    Dim Y As Integer
    For n = 3 To 3
        For Y = 1 To GridSales.Cols - 1
            GridSales.Col = Y
            GridSales.Row = n
            GridSales.CellBackColor = vbWhite
        Next
    Next
    GridSales.TextMatrix(3, 1) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(3, 2) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(3, 3) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(3, 4) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(3, 5) = "EXPOERT & DOMESTIC"
    GridSales.Col = 1
    GridSales.Row = 3
    GridSales.CellAlignment = flexAlignCenterTop
    GridSales.CellBackColor = vbGreen
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(3) = True
   
    GridSales.Row = 1
    GridSales.Col = 1
    GridSales.CellBackColor = &HC0FFC0
    GridSales.CellFontBold = True
            
    GridSales.Rows = GridSales.Rows - 1
    
    'Srinox Sales
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('SAL','EXS') And YearCode = '" + mYearCode + "' And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0) And Party = '079114319'"
    GridSales.Rows = 6
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(5, 1) = "Srinox"
            GridSales.TextMatrix(5, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridSales.TextMatrix(5, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridSales.TextMatrix(5, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridSales.TextMatrix(5, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mYearCode = GetYearCode(Now)
    GridOAProd.Cols = 8
    GridOAProd.Rows = 5
    GridOAProd.Width = frmmain.Width - 600
    For i = 1 To 5
        GridSales.Col = i
        GridSales.Row = 5
        GridSales.CellBackColor = vbWhite
    Next
    
    
    For i = 1 To 5
        GridOAProd.Col = i
        GridOAProd.Row = 1
        GridOAProd.CellBackColor = vbWhite
    Next
    
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 2
        GridOAProd.CellForeColor = vbBlack
    Next
    
    GridOAProd.Rows = GridOAProd.Rows + 1
    GridOAProd.FixedRows = 1
    GridOAProd.GridLinesFixed = flexGridNone
    
    
    mStr = "Select Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('SAL','EXS') And YearCode = '" + mYearCode + "'  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL','EXS') And TotQty<>0) Group By Code Order by code desc"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
        
    
    
    i = 1
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 2
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
           GridOAProd.TextMatrix(i, 1) = mRs.Fields(0)
           GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
           GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
           GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
           GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
            GridOAProd.Col = 1
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 2
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 3
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 4
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 5
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            
            i = i + 1
            GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    m = 0
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    GridOAProd.Height = GridOAProd.Rows * 500
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
        
    
    
    m = 0
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    GridOAProd.Width = m
    GridSales.Width = GridOAProd.Width
    
    GridOAProd.Height = GridOAProd.Rows * 500
    
    GridOAProd.Cols = 6
    
    GridSales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    GridSales.Left = 100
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
    GridOA.TextMatrix(2, 2) = "Sales Qty"
    GridOA.TextMatrix(2, 3) = "Value"
    
    GridOA.TextMatrix(1, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 5) = "CURRENT MONTH"
    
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
    
    
    GridOAProd.Visible = True
    
   ' mStr = "Select Round(Sum(totQty),0) as Qty,Round(Sum(Amt1),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then totQty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Amt1 Else 0 End),0) as CurrmnthAmt From Sales Where Branch='HO' And  Type ='EXS'  And YearCode='" + mYearCode + "' "
    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('EXS') And YearCode = '" + mYearCode + "'  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0)"
    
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
    GridOA.Top = GridSales.Top
    
    
    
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
'            mQty = mQty + mRs.Fields(0)
'            mVal = mVal + mRs.Fields(1)
'            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
'            mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mStr = "Select 'Srinox' as P, Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('EXS') And YearCode = '" + mYearCode + "'  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0) and Party ='079114319'"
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
'                mQty = mQty + mRs.Fields(1)
'                mVal = mVal + mRs.Fields(2)
'                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
'                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    
    mStr = "Select Code,Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('EXS') And YearCode='" + mYearCode + "'   And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('EXS') And TotQty<>0) Group By Code"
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
   ' mOAtype = ReadFile1(App.Path + "\TfatOATypeDom.Inf")

    'mStr = "Select Round(Sum(Abs(case when Qtyexc= 0 then Qty else Qtyexc End)),0) as Qty,Round(Sum(Abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(case when Qtyexc=0 then Qty Else Qtyexc end ) Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  YearCode='" + mYearCode + "' And Type ='SAL' "

    mStr = "Select Round(Sum(Abs(Case When Qtyexc=0 then abs(Qty) else Qtyexc End )),0) as Qty,Round(Sum(abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Case When Qtyexc=0 then abs(Qty) else Qtyexc End  Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(amt) else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type in ('SAL') And YearCode = '" + mYearCode + "'  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL') And TotQty<>0)"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly



    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0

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
'            mQty = mQty + mRs.Fields(0)
'            mVal = mVal + mRs.Fields(1)
'            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
'            mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            mRs.MoveNext
        Loop
    End If
    mRs.Close



    mStr = "Select Code,Round(Sum(abs(Case when Qtyexc= 0 then Qty else Qtyexc End )),0) as Qty,Round(Sum(Abs(Amt)),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(case When Qtyexc = 0 then Qty else Qtyexc End) Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Abs(Amt) Else 0 End),0) as CurrmnthAmt From Stock Where Branch='HO' And  Type ='SAL' And YearCode='" + mYearCode + "'  And YearCode+Type+prefix+srl in (Select Yearcode+type+prefix+srl From Sales Where Branch ='HO' And YearCode ='" + mYearCode + "' And Type in ('SAL') And TotQty<>0) Group by code "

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
'
'
'
    
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridOA.Rows = i
    GridOA.Width = m
    GridOA.Height = GridOA.Rows * 500
    GridOA.Top = 0
    GridSales.Top = 0
    GridOAProd.Top = GridSales.Height
    GridOA.Left = CmdOABook.Width + 500
    GridSales.ColWidth(0) = 0
    GridOA.ColWidth(0) = 0
    GridSales.Left = GridOA.Width + (CmdOABook.Width * 2)
    GridOAProd.Left = GridSales.Left
    GridOAProd.Top = GridSales.Height - 950
    GridOAProd.Rows = GridOAProd.Rows - 1
    GridOAProd.Height = GridOAProd.Rows * 500
    GridSales.Height = GridSales.Rows * 450
    GridSales.FixedRows = 1
    For i = 1 To GridOA.Rows - 1
        GridOA.RowHeight(i) = 300
    Next
    
End Sub


Private Sub Command1_Click()
    GridOA.Visible = True:      Grid.Visible = False:    GridSales.ScrollBars = flexScrollBarNone:    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String:     mYearCode = GetYearCode(Now)
    Dim mOAType As String
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
   mStr = "   Select   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Round(Pending,0)*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(round(Pending,0)*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "

    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridSales.Clear
    GridOA.Clear
    GridOAProd.Clear
    GridSales.Cols = 6
    GridSales.Rows = 4
    GridSales.FixedRows = 3
    GridSales.Col = 0
    GridSales.Row = 0
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 11
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontName = "Tahoma"
    GridSales.CellFontUnderline = True
    GridSales.ColWidth(0) = 1600
    GridSales.RowHeight(0) = 450
    GridSales.GridLinesFixed = flexGridDots
    GridSales.Width = frmmain.Width - 600
    Dim i As Integer
    For i = 1 To 3
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    GridSales.TextMatrix(1, 2) = "AS ON DATE"
    GridSales.TextMatrix(1, 3) = "AS ON DATE"
    GridSales.Col = 2
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    GridSales.TextMatrix(2, 1) = " "
    GridSales.TextMatrix(2, 2) = "Pending"
    GridSales.TextMatrix(2, 3) = "Value"
    GridSales.TextMatrix(2, 4) = "Pending"
    GridSales.TextMatrix(2, 5) = "Value"
    GridSales.TextMatrix(1, 4) = "CURRENT MONTH"
    GridSales.TextMatrix(1, 5) = "CURRENT MONTH"
    GridSales.Col = 4
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    For i = 3 To 4
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    For i = 1 To GridSales.Cols - 1
        GridSales.Col = i
        GridSales.Row = 2
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 8
        GridSales.CellForeColor = vbBlack
    Next
    GridSales.Rows = GridSales.Rows + 1
    GridSales.FixedRows = 1
    GridSales.GridLinesFixed = flexGridNone
    i = 4
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(i, 1) = "Total"
            GridSales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridSales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridSales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridSales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mPending = mPending + IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            mVal = mVal + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            mPendingCurrMonth = mPendingCurrMonth + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            mValCurrMonth = mValCurrMonth + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            GridSales.Row = i
            GridSales.Col = 1
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            GridSales.Row = i
            GridSales.Col = 2
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            GridSales.Row = i
            GridSales.Col = 3
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            GridSales.Row = i
            GridSales.Col = 4
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            GridSales.Row = i
            GridSales.Col = 5
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
             i = i + 1
            GridSales.Rows = GridSales.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    Dim n As Integer, m As Integer
    For n = 1 To GridSales.Cols - 1
        GridSales.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    GridSales.Height = GridSales.Rows * 450
    For n = 1 To 4
        GridSales.Col = n
        GridSales.Row = i
        GridSales.CellAlignment = flexAlignRightBottom
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    Dim Y As Integer
    For n = 3 To 3
        For Y = 1 To GridSales.Cols - 1
            GridSales.Col = Y
            GridSales.Row = n
            GridSales.CellBackColor = vbWhite
        Next
    Next
    GridSales.TextMatrix(3, 1) = "EXPORT & DOMESTIC"
    GridSales.TextMatrix(3, 2) = "EXPORT & DOMESTIC"
    GridSales.TextMatrix(3, 3) = "EXPORT & DOMESTIC"
    GridSales.TextMatrix(3, 4) = "EXPORT & DOMESTIC"
    GridSales.TextMatrix(3, 5) = "EXPORT & DOMESTIC"
    GridSales.Col = 1
    GridSales.Row = 3
    GridSales.CellAlignment = flexAlignCenterTop
    GridSales.CellBackColor = vbGreen
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(3) = True
    GridSales.Row = 1
    GridSales.Col = 1
    GridSales.CellBackColor = &HC0FFC0
    GridSales.CellFontBold = True
    GridSales.Rows = GridSales.Rows - 1
    GridOAProd.Clear
    mYearCode = GetYearCode(Now)
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
    GridOAProd.Cols = 8
    GridOAProd.Rows = 4
    GridOAProd.Width = frmmain.Width - 600
    For i = 1 To 5
        GridOAProd.Col = i
        GridOAProd.Row = 1
        GridOAProd.CellBackColor = vbWhite
    Next
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 2
        GridOAProd.CellForeColor = vbBlack
    Next
    GridOAProd.Rows = GridOAProd.Rows + 1
    GridOAProd.FixedRows = 1
    GridOAProd.GridLinesFixed = flexGridNone
    mStr = "   Select   Ordersstk.Code, Sum(Round(Pending,0)) as PendingQty,Sum(Round(Round(Pending,0)*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Round(Pending,0)*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1  Group By Ordersstk.Code"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    i = 3
    mPending = 0: mPending = 0: mVal = 0: mValPending = 0
    mPendingCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
    GridOAProd.Rows = 6
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOAProd.TextMatrix(1, 1) = "SSPS"
                GridOAProd.TextMatrix(1, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(1, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(1, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(1, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                mPending = mPending + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                mVal = mVal + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                mPendingCurrMonth = mPendingCurrMonth + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                mValCurrMonth = mValCurrMonth + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOAProd.TextMatrix(2, 1) = "SSTS & SSUS"
                GridOAProd.TextMatrix(2, 2) = Val(GridOAProd.TextMatrix(2, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(2, 3) = Val(GridOAProd.TextMatrix(2, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(2, 4) = Val(GridOAProd.TextMatrix(2, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(2, 5) = Val(GridOAProd.TextMatrix(2, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridOAProd.TextMatrix(3, 1) = "SSBS"
                GridOAProd.TextMatrix(3, 2) = Val(GridOAProd.TextMatrix(3, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(3, 3) = Val(GridOAProd.TextMatrix(3, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(3, 4) = Val(GridOAProd.TextMatrix(3, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(3, 5) = Val(GridOAProd.TextMatrix(3, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            End If
            
            GridOAProd.Col = 1
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 2
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 3
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 4
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            GridOAProd.Col = 5
            GridOAProd.Row = i
            GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    m = 0
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.ColWidth(n) = 1700
        m = m + 1300
    Next
    GridOAProd.Height = GridOAProd.Rows * 500
    mOAType = ReadFile1(App.Path + "\TfatOAType40.inf")
    mStr = "   Select ' ' ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    mPending = 0: mPending = 0: mVal = 0: mValPending = 0
    mPendingCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
    GridOAProd.Rows = 12
    i = 4
    For i = 1 To 5
        GridOAProd.Col = i
        GridOAProd.Row = 4
        GridOAProd.CellAlignment = flexAlignCenterTop
        GridOAProd.CellFontBold = True
    Next
    i = 5
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(5, 1) = "40"
                GridOAProd.TextMatrix(5, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(5, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(5, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(5, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    '41
     mOAType = ReadFile1(App.Path + "\TfatOAType41.inf")
    mStr = "   Select  '',  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    'i = 3
    mPending = 0: mPending = 0: mVal = 0: mValPending = 0
    mPendingCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
    GridOAProd.Rows = 12
    i = 6
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "41"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
     '42
     mOAType = ReadFile1(App.Path + "\TfatOAType42.inf")
     mStr = "   Select  '',  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    GridOAProd.Rows = 12
    i = 7
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "42"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
  '43
     mOAType = ReadFile1(App.Path + "\TfatOAType43.inf")
   mStr = "   Select  '',  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
        
    
    
    'i = 3
    mPending = 0: mPending = 0: mVal = 0: mValPending = 0
    mPendingCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 12
    i = 8
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "43"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    '44
    mOAType = ReadFile1(App.Path + "\TfatOAType44.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
    GridOAProd.Rows = 16
    i = 9
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "44"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    '45
    mOAType = ReadFile1(App.Path + "\TfatOAType45.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    i = 10
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "45"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    '46
    mOAType = ReadFile1(App.Path + "\TfatOAType46.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
    mPending = 0: mPending = 0: mVal = 0: mValPending = 0
    mPendingCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    'GridOAProd.Rows = 12
    i = 11
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "46"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
       'Srinox
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = "   Select '',   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1  And Party = '079114319'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    mPending = 0: mPending = 0: mVal = 0: mValPending = 0
    mPendingCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    'GridOAProd.Rows = 12
    i = 12
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "Srinox"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    '32
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
    
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select Ordersstk.xOd ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1  And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') Group By Xod"
    CnnDatabase.Execute mStr
    
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select ' ',Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAmt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=32.00"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    GridOAProd.Rows = 14
    i = 13
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "32 And Below"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    '61 And Below
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select Ordersstk.xOd ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1  And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') Group By Xod"
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    
    mStr = "Select ' ',Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAmt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=61.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    GridOAProd.Rows = 15
    i = 14
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = "61 And Below"
                GridOAProd.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOAProd.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOAProd.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOAProd.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
  
    
    m = 0
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    GridOAProd.Width = m
    GridSales.Width = GridOAProd.Width
    
    GridOAProd.Height = GridOAProd.Rows * 500
    
    GridOAProd.Cols = 6
    'EXPORT OA
      mOAType = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    
    GridSales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    GridSales.Left = 100
    GridOAProd.Left = 100
    
    
    GridOA.Cols = 8
    GridOA.Rows = 4
    GridOA.FixedRows = 1
   ' GridOA.TextMatrix(0, 1) = "Export OA"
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
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = &HC0FFC0
    Next
    
    GridOA.TextMatrix(1, 2) = "AS ON DATE"
    GridOA.TextMatrix(1, 3) = "AS ON DATE"
    GridOA.Col = 2
    GridOA.Row = 1
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    
    
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(1) = True
    
    
    GridOA.TextMatrix(2, 1) = "Code"
    GridOA.TextMatrix(2, 2) = "Pending"
    GridOA.TextMatrix(2, 3) = "Value"
    
    GridOA.TextMatrix(1, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 5) = "CURRENT MONTH"
    
    GridOA.TextMatrix(2, 4) = "Pending"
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
    
    
    
    
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    GridOA.Width = frmmain.Width - 600
    GridOA.Rows = 8
    GridOA.Rows = 24
    GridOA.Top = GridSales.Top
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
    mStr = "   Select  Ordersstk.Code,  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 Group By Ordersstk.Code "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    For i = 5 To 15
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = i
            GridOA.CellBackColor = vbWhite
        Next
    Next
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOA.TextMatrix(5, 1) = "SSPS"
                GridOA.TextMatrix(5, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(5, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(5, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(5, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOA.TextMatrix(6, 1) = "SSTS & SSUS"
                GridOA.TextMatrix(6, 2) = Val(GridOA.TextMatrix(6, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(6, 3) = Val(GridOA.TextMatrix(6, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(6, 4) = Val(GridOA.TextMatrix(6, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(6, 5) = Val(GridOA.TextMatrix(6, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridOA.TextMatrix(7, 1) = "SSBS"
                GridOA.TextMatrix(7, 2) = Val(GridOA.TextMatrix(7, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(7, 3) = Val(GridOA.TextMatrix(7, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(7, 4) = Val(GridOA.TextMatrix(7, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(7, 5) = Val(GridOA.TextMatrix(7, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    '40 export
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp40.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(9, 1) = "40"
                GridOA.TextMatrix(9, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(9, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(9, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(9, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp41.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(10, 1) = "41"
                GridOA.TextMatrix(10, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(10, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(10, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(10, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '42
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp42.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(11, 1) = "42"
                GridOA.TextMatrix(11, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(11, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(11, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(11, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp43.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(12, 1) = "43"
                GridOA.TextMatrix(12, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(12, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(12, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(12, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '44
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp44.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(13, 1) = "44"
                GridOA.TextMatrix(13, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(13, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(13, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(13, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '45
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp45.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(14, 1) = "45"
                GridOA.TextMatrix(14, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(14, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(14, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(14, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '46
    mOAType = ReadFile1(App.Path + "\TfatOaTypeExp46.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(15, 1) = "46"
                GridOA.TextMatrix(15, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(15, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(15, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(15, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    'Srinox
    mOAType = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1  And Party = '079114319'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(16, 1) = "Srinox "
                GridOA.TextMatrix(16, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(16, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(16, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(16, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    '32 Size
    mOAType = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select    Ordersstk.xOd,Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
         & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
         & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1   And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') Group By Ordersstk.xOd "

    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
   
    mStr = "Select Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAMt,Sum(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOD Where  isnull(cast(xod as money),0) <=32.00"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(17, 1) = "32 And Below "
                GridOA.TextMatrix(17, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(17, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(17, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(17, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '61 Size
    mOAType = ReadFile1(App.Path + "\TfatOATypeExport.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select    Ordersstk.xOd,Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
         & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
         & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1   And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') group By xOd "

    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
   
    mStr = "Select Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAMt,Sum(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOD Where  isnull(cast(xod as money),0) <=61.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(18, 1) = "61 And Below "
                GridOA.TextMatrix(18, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(18, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(18, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(18, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    GridOA.TextMatrix(19, 1) = "DOMESTIC "
    GridOA.TextMatrix(19, 2) = "DOMESTIC "
    GridOA.TextMatrix(19, 3) = "DOMESTIC "
    GridOA.TextMatrix(19, 4) = "DOMESTIC "
    GridOA.TextMatrix(19, 5) = "DOMESTIC "
    GridOA.TextMatrix(19, 0) = "-"
    GridOA.MergeRow(19) = True
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 19
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
        GridOA.CellBackColor = vbGreen
    Next
    mOAType = ReadFile1(App.Path + "\TfatOATypeDom.Inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridOA.TextMatrix(20, 1) = "TOTAL"
            GridOA.Row = 20
            GridOA.Col = 1
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 20
            GridOA.Col = 2
            GridOA.CellBackColor = &H8000000F
            GridOA.CellFontBold = True
            GridOA.Row = 20
            GridOA.Col = 3
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 20
            GridOA.Col = 4
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.Row = 20
            GridOA.Col = 5
            GridOA.CellFontBold = True
            GridOA.CellBackColor = &H8000000F
            GridOA.TextMatrix(20, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridOA.TextMatrix(20, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridOA.TextMatrix(20, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridOA.TextMatrix(20, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    mStr = "   Select  Ordersstk.Code,  Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 group by Ordersstk.code "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOA.Rows = 33
    For i = 20 To 30
        For m = 1 To 5
            GridOA.Col = m
            GridOA.Row = i
            GridOA.CellBackColor = vbWhite
        Next
    Next
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If mRs.Fields(0) = "SSPS" Then
                GridOA.TextMatrix(21, 1) = "SSPS"
                GridOA.TextMatrix(21, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(21, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(21, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(21, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSTS" Or mRs.Fields(0) = "SSUS" Then
                GridOA.TextMatrix(22, 1) = "SSTS & SSUS"
                GridOA.TextMatrix(22, 2) = Val(GridOA.TextMatrix(22, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(22, 3) = Val(GridOA.TextMatrix(22, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(22, 4) = Val(GridOA.TextMatrix(22, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(22, 5) = Val(GridOA.TextMatrix(22, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            ElseIf mRs.Fields(0) = "SSBS" Then
                GridOA.TextMatrix(23, 1) = "SSBS"
                GridOA.TextMatrix(23, 2) = Val(GridOA.TextMatrix(23, 2)) + IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(23, 3) = Val(GridOA.TextMatrix(23, 3)) + IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(23, 4) = Val(GridOA.TextMatrix(23, 4)) + IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(23, 5) = Val(GridOA.TextMatrix(23, 5)) + IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            End If
    
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    '40 export
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom40.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(24, 1) = "40"
                GridOA.TextMatrix(24, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(24, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(24, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(24, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom41.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(25, 1) = "41"
                GridOA.TextMatrix(25, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(25, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(25, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(25, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom42.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(26, 1) = "42"
                GridOA.TextMatrix(26, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(26, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(26, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(26, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom43.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(27, 1) = "43"
                GridOA.TextMatrix(27, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(27, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(27, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(27, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '44
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom44.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(28, 1) = "44"
                GridOA.TextMatrix(28, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(28, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(28, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(28, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '45
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom45.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(29, 1) = "45"
                GridOA.TextMatrix(29, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(29, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(29, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(29, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    '46
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom46.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt,  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode   And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 "
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(30, 1) = "46"
                GridOA.TextMatrix(30, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(30, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(30, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(30, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    'Srinox
    mOAType = ReadFile1(App.Path + "\TfatOaTypeDom.inf")
    mStr = "   Select    Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode   And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)  And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "'  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1 And Party = '079114319'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(31, 1) = "Srinox"
                GridOA.TextMatrix(31, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
                GridOA.TextMatrix(31, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(31, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(31, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
        mRs.MoveNext
        Loop
    End If
    mRs.Close
    GridOA.Rows = 34
    GetPending3261
    For i = 1 To GridOA.Rows - 1
        GridOA.RowHeight(i) = 300
    Next
     GridOA.Left = GridOA.Left - 500
End Sub

Private Sub Command2_Click()

    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    GridSales.Clear
    GridOA.Clear
    
    GridOA.Visible = False
    Grid.Visible = False
    
    GridOAProd.Clear
    Dim mOAType As String
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
     mStr = " Select 'Total' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())+ 1  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())+1  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate()) + 1 Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())+1  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where Branch = 'HO' And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS'      And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridSales.Cols = 28
    GridSales.Rows = 4
    GridSales.FixedRows = 3
    GridSales.Col = 0
    GridSales.Row = 0
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 11
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontName = "Tahoma"
    GridSales.CellFontUnderline = True
    GridSales.ColWidth(0) = 1600
    GridSales.RowHeight(0) = 450
    GridSales.GridLinesFixed = flexGridDots
    
    GridSales.Width = frmmain.Width - 600
        
    Dim i As Integer
    
    
    For i = 1 To 3
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    
    GridSales.TextMatrix(1, 1) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 2) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 3) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 4) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 5) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 6) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 7) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 8) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 9) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 10) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 11) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 12) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 13) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 14) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 15) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 16) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 17) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 18) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 19) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 20) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 21) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 22) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 23) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 24) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 25) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 26) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 27) = "CURRENT YEAR"
    GridSales.Col = 2
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    
    
    
    GridSales.TextMatrix(2, 2) = "Total"
    GridSales.TextMatrix(2, 3) = "Total"
    
    GridSales.Col = 2
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(2) = True
    
    GridSales.TextMatrix(3, 2) = "Qty"
    GridSales.TextMatrix(3, 3) = "Value"
    
    
    GridSales.TextMatrix(2, 4) = "April"
    GridSales.TextMatrix(2, 5) = "April"
    
    GridSales.Col = 4
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(2) = True
    
    GridSales.TextMatrix(3, 4) = "Qty"
    GridSales.TextMatrix(3, 5) = "Value"
    
    
    GridSales.TextMatrix(2, 6) = "May"
    GridSales.TextMatrix(2, 7) = "May"
    
    GridSales.Col = 6
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 8) = "June"
    GridSales.TextMatrix(2, 9) = "June"
    
    GridSales.Col = 8
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 10) = "July"
    GridSales.TextMatrix(2, 11) = "July"
    
    GridSales.Col = 10
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 12) = "August"
    GridSales.TextMatrix(2, 13) = "August"
    
    GridSales.Col = 12
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 14) = "September"
    GridSales.TextMatrix(2, 15) = "September"
    
    GridSales.Col = 14
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 16) = "October"
    GridSales.TextMatrix(2, 17) = "October"
    
    GridSales.Col = 16
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 18) = "November"
    GridSales.TextMatrix(2, 19) = "November"
    
    GridSales.Col = 18
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 20) = "December"
    GridSales.TextMatrix(2, 21) = "December"
    
    GridSales.Col = 20
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 22) = "January"
    GridSales.TextMatrix(2, 23) = "January"
    
    GridSales.Col = 22
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 24) = "February"
    GridSales.TextMatrix(2, 25) = "February"
    
    GridSales.Col = 24
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.TextMatrix(2, 26) = "March"
    GridSales.TextMatrix(2, 27) = "March"
    
    GridSales.Col = 26
    GridSales.Row = 2
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    
    
    GridSales.TextMatrix(3, 6) = "Qty"
    GridSales.TextMatrix(3, 7) = "Value"
    GridSales.TextMatrix(3, 8) = "Qty"
    GridSales.TextMatrix(3, 9) = "Value"
    GridSales.TextMatrix(3, 10) = "Qty"
    GridSales.TextMatrix(3, 11) = "Value"
    GridSales.TextMatrix(3, 12) = "Qty"
    GridSales.TextMatrix(3, 13) = "Value"
    GridSales.TextMatrix(3, 14) = "Qty"
    GridSales.TextMatrix(3, 15) = "Value"
    GridSales.TextMatrix(3, 16) = "Qty"
    GridSales.TextMatrix(3, 17) = "Value"
    GridSales.TextMatrix(3, 18) = "Qty"
    GridSales.TextMatrix(3, 19) = "Value"
    GridSales.TextMatrix(3, 20) = "Qty"
    GridSales.TextMatrix(3, 21) = "Value"
    GridSales.TextMatrix(3, 22) = "Qty"
    GridSales.TextMatrix(3, 23) = "Value"
    GridSales.TextMatrix(3, 24) = "Qty"
    GridSales.TextMatrix(3, 25) = "Value"
    GridSales.TextMatrix(3, 26) = "Qty"
    GridSales.TextMatrix(3, 27) = "Value"
    
    For i = 1 To GridSales.Cols - 1
        GridSales.Col = i
        GridSales.Row = 2
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 8
        GridSales.CellForeColor = vbBlack
        GridSales.CellBackColor = &HFFFFC0
    Next
    
    
    
    For i = 1 To GridSales.Cols - 1
        GridSales.Col = i
        GridSales.Row = 3
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 8
        GridSales.CellForeColor = vbBlack
        GridSales.CellBackColor = &HFFFFC0
    Next
    
    GridSales.Rows = GridSales.Rows + 1
    'GridSales.BorderStyle = flexBorderSingle
    
    GridSales.Col = 0
    GridSales.Row = 3
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 10
    GridSales.CellForeColor = vbBlack
   
    GridSales.FixedRows = 2
    GridSales.GridLinesFixed = flexGridNone
     
    GridSales.Rows = 6
    GridSales.TextMatrix(4, 1) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 2) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 3) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 4) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 5) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 6) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 7) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 8) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 9) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 10) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 11) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 12) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 13) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 14) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 15) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 16) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 17) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 18) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 19) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 20) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 21) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 22) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 23) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 24) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 25) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 26) = "EXPOERT & DOMESTIC"
    GridSales.TextMatrix(4, 27) = "EXPOERT & DOMESTIC"
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(4) = True
    
    For n = 1 To GridSales.Cols - 1
        GridSales.Row = 4
        GridSales.Col = n
        GridSales.CellForeColor = vbBlack
        GridSales.CellFontBold = True
        GridSales.CellBackColor = vbGreen
        GridSales.CellAlignment = flexAlignCenterTop
    Next
    
    
    
    GridSales.Rows = 6
    i = 5
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(i, 1) = "Total"
            GridSales.Col = 1
            GridSales.Row = i
            GridSales.CellFontBold = True
                GridSales.CellBackColor = &HC0C0C0
            
            For n = 2 To GridSales.Cols - 1
                GridSales.TextMatrix(i, n) = IIf(IsNull(mRs.Fields(n - 1)) = True, 0, mRs.Fields(n - 1))
                GridSales.Col = n
                GridSales.Row = i
                GridSales.CellFontBold = True
                GridSales.CellBackColor = &HC0C0C0
            Next
            i = i + 1
            GridSales.Rows = GridSales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
     mStr = " Select Code ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())+ 1  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate()) +1 Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())+1  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate()) + 1 Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())+1  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And  Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1)      else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0  And Subtype = 'OS'      And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) group By Code"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(i, 1) = mRs.Fields(0)
            GridSales.TextMatrix(i, 2) = mRs.Fields(1)
            GridSales.TextMatrix(i, 3) = mRs.Fields(2)
            GridSales.TextMatrix(i, 4) = mRs.Fields(3)
            GridSales.TextMatrix(i, 5) = mRs.Fields(4)
            GridSales.TextMatrix(i, 6) = mRs.Fields(5)
            GridSales.TextMatrix(i, 7) = mRs.Fields(6)
            GridSales.TextMatrix(i, 8) = mRs.Fields(7)
            GridSales.TextMatrix(i, 9) = mRs.Fields(8)
            GridSales.TextMatrix(i, 10) = mRs.Fields(9)
            GridSales.TextMatrix(i, 11) = mRs.Fields(10)
            GridSales.TextMatrix(i, 12) = mRs.Fields(11)
            GridSales.TextMatrix(i, 13) = mRs.Fields(12)
            GridSales.TextMatrix(i, 14) = mRs.Fields(13)
            GridSales.TextMatrix(i, 15) = mRs.Fields(14)
            GridSales.TextMatrix(i, 16) = mRs.Fields(15)
            GridSales.TextMatrix(i, 17) = mRs.Fields(16)
            GridSales.TextMatrix(i, 18) = mRs.Fields(17)
            GridSales.TextMatrix(i, 19) = mRs.Fields(18)
            GridSales.TextMatrix(i, 20) = mRs.Fields(19)
            GridSales.TextMatrix(i, 21) = mRs.Fields(20)
            GridSales.TextMatrix(i, 22) = mRs.Fields(21)
            GridSales.TextMatrix(i, 23) = mRs.Fields(22)
            GridSales.TextMatrix(i, 24) = mRs.Fields(23)
            GridSales.TextMatrix(i, 25) = mRs.Fields(24)
            GridSales.TextMatrix(i, 26) = mRs.Fields(25)
            GridSales.TextMatrix(i, 27) = mRs.Fields(26)
            
            i = i + 1
            GridSales.Rows = GridSales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
    
    
    
   
    For i = 1 To GridSales.Rows - 1
        
        For n = 1 To GridSales.Cols - 1
            GridSales.ColWidth(n) = 1300
            If i > 5 Then
            GridSales.Row = i
            GridSales.Col = n
            GridSales.CellBackColor = vbWhite
            End If
        Next
    Next
    
    
    
    GridSales.Height = GridSales.Rows * 450
    Dim Y As Integer
    GridSales.ColWidth(0) = 0
    GridSales.Rows = GridSales.Rows - 1
    GridSales.Left = CmdOABook.Width + 500
    GridOA.Left = CmdOABook.Width + GridSales.Width + 500
    GridSales.Width = frmmain.Width - CmdOABook.Width
    GridSales.ScrollBars = flexScrollBarBoth
    GridOA.Visible = False
    GridOAProd.Visible = True
    GridOAProd.Top = GridSales.Height
    GridOAProd.Left = GridSales.Left
    GridOAProd.Rows = 4
    GridOAProd.Cols = 28
    GridOAProd.Width = GridSales.Width
    
    
    
    mYearCode = GetYearCode(Now)
    mYearCode = mYearCode - 1
    mYearCode = "00" + CStr(mYearCode)
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
     mStr = " Select 'Total' ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And  YearCode= '" + mYearCode + "' And Closeflag=0 and cancflag = 0  And Subtype = 'OS'      And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) "
    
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
        
    'Dim i As Integer
    
    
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
    'GridOAProd.BorderStyle = flexBorderSingle
    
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
'    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
'
'    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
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
    
    
    mOAType = ReadFile1(App.Path + "\TfatOAType.inf")
     mStr = " Select Code ," _
     & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as AprTot, " _
     & " Round(Sum(Case When Month(Docdate) = 4 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Apramt," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as MayTot," _
    & " Round(Sum(Case When Month(Docdate) = 5 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty*rate) Else 0 End),0) as Mayamt," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as JunTot," _
    & " Round(Sum(Case When Month(Docdate) = 6 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty*rate) Else 0 End),0) as Junamt," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty) Else 0 End),0) as JulyTot," _
    & " Round(Sum(Case When Month(Docdate) = 7 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Julyamt," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as AugTot," _
    & " Round(Sum(Case When Month(Docdate) = 8 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Augamt," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty) Else 0 End),0) as SepTot," _
    & " Round(Sum(Case When Month(Docdate) = 9 And YEAR(docdate) = Year(Getdate()) -1 Then Abs(Qty*rate) Else 0 End),0) as Sepamt," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as OctTot," _
    & " Round(Sum(Case When Month(Docdate) = 10 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Octamt," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as NovTot," _
    & " Round(Sum(Case When Month(Docdate) = 11 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Novamt," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty) Else 0 End),0) as DecTot," _
    & " Round(Sum(Case When Month(Docdate) = 12 And YEAR(docdate) = Year(Getdate())-1  Then Abs(Qty*rate) Else 0 End),0) as Decamt," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as JanTot," _
    & " Round(Sum(Case When Month(Docdate) = 1 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Janamt," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as FebTot," _
    & " Round(Sum(Case When Month(Docdate) = 2 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Febamt," _
    & " Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty) Else 0 End),0) as MarTot,     Round(Sum(Case When Month(Docdate) = 3 And YEAR(docdate) = Year(Getdate())  Then Abs(Qty*rate) Else 0 End),0) as Maramt     from Ordersstk  Where  Branch = 'HO' And YearCode= '" + mYearCode + "' And Closeflag=0 and cancflag = 0 And  Subtype = 'OS'      And Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') And Type in (Select code from doctypes where branch ='HO' and code+'-'+Name in (" + mOAType + ")) group By Code"
    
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
            GridOAProd.ColWidth(n) = 1300
            If i > 5 Then
            GridOAProd.Row = i
            GridOAProd.Col = n
            GridOAProd.CellBackColor = vbWhite
            End If
        Next
    Next
    
    GridOAProd.Left = GridSales.Left
    GridOAProd.ColWidth(0) = 0
    GridSales.ScrollBars = flexScrollBarBoth
    
'    For i = 1 To GridSales.Cols - 1
'        GridSales.ColWidth(i) = TextWidth(GridSales.TextMatrix(5, i)) + 500
'    Next
'    For i = 1 To GridOAProd.Cols - 1
'        GridOAProd.ColWidth(i) = TextWidth(GridOAProd.TextMatrix(5, i)) + 500
'    Next
    GridOAProd.Visible = True
    GridSales.Visible = True
    GridOAProd.Top = GridSales.Top + GridSales.Height + 500
    GridOAProd.Height = GridOAProd.Rows * 500
    GridOAProd.Width = GridSales.Width
End Sub

Private Sub Command3_Click()
    GridOA.Visible = True
    Grid.Visible = False
    GridSales.ScrollBars = flexScrollBarNone
    Dim mRs As New ADODB.Recordset
    Dim mYearCode As String
     Dim n As Integer, m As Integer
    mYearCode = GetYearCode(Now)
  '  PicPurch.Visible = False
  '  picSales.Visible = True
    GridSales.Clear
    GridOA.Clear
    GridOAProd.Clear
    Dim mOAType As String
   ' mOAtype = ReadFile1(App.Path + "\TfatOAType.inf")
    mStr = " Select " _
    & " Round(Sum((Qty)),0) as Qty,Round(Sum(Ordersstk.Qty*Rate),0) as Amt,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty) Else 0 End),0) as CurrmonthTot,Round(Sum(Case When Month(Docdate) = Month(Getdate()) Then Abs(Qty*rate) Else 0 End),0) as CurrMonamt from Ordersstk  Where Branch = 'Ho' And Type in ('SDR','SIR','SII','PDI','PDW','MRI','PDI','SDR') " _
    & " And Yearcode = '0010104'+case when month(getdate())=1 or month(getdate()) =2 or month(getdate()) =3 then convert(varchar(4),YEAR(GETDATE())-1) else convert(varchar(4),YEAR(GETDATE()))  end And Closeflag=0 and cancflag = 0 And Subtype = 'OP'  "
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridSales.Cols = 6
    GridSales.Rows = 4
    GridSales.FixedRows = 3
    GridSales.Col = 0
    GridSales.Row = 0
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 11
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontName = "Tahoma"
    GridSales.CellFontUnderline = True
    GridSales.ColWidth(0) = 1600
    GridSales.RowHeight(0) = 450
    GridSales.GridLinesFixed = flexGridDots
    
    GridSales.Width = frmmain.Width - 600
'    GridSales.Top = picSales.Top - 1000
        
    Dim i As Integer
    
    
    For i = 1 To 3
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    
    GridSales.TextMatrix(1, 2) = "CURRENT YEAR"
    GridSales.TextMatrix(1, 3) = "CURRENT YEAR"
    'GridSales.TextMatrix(1, 4) = "CURRENT YEAR"
    'GridSales.TextMatrix(1, 5) = "CURRENT YEAR"
    GridSales.Col = 2
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    
    
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    
    
    GridSales.TextMatrix(2, 1) = " "
    GridSales.TextMatrix(2, 2) = "Qty"
    GridSales.TextMatrix(2, 3) = "Value"
    
    GridSales.TextMatrix(2, 4) = "Qty"
    GridSales.TextMatrix(2, 5) = "Value"
    
    'GridSales.TextMatrix(1, 6) = "CURRENT MONTH"
    'GridSales.TextMatrix(1, 7) = "CURRENT MONTH"
    GridSales.TextMatrix(1, 4) = "CURRENT MONTH"
    GridSales.TextMatrix(1, 5) = "CURRENT MONTH"
    GridSales.Col = 4
    GridSales.Row = 1
    GridSales.CellForeColor = vbBlack
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(1) = True
    For i = 3 To 4
        GridSales.Col = i
        GridSales.Row = 1
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    
    
    For i = 1 To GridSales.Cols - 1
        GridSales.Col = i
        GridSales.Row = 2
        GridSales.CellAlignment = flexAlignCenterTop
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 8
        GridSales.CellForeColor = vbBlack
    Next
    
    
    GridSales.Rows = GridSales.Rows + 1
    
    GridSales.TextMatrix(1, 0) = "PO Booking"
    
    GridSales.Col = 0
    GridSales.Row = 3
    GridSales.CellFontBold = True
    GridSales.CellFontSize = 10
    GridSales.CellForeColor = vbBlack
   
    GridSales.FixedRows = 1
    GridSales.GridLinesFixed = flexGridNone
    'GridSales.Rows = GridSales.Rows + 1
    
    i = 4
    Dim mQty As Double, mPending As Double, mVal As Double, mValPending As Double
    
    Dim mQtyCurrMonth As Double, mPendingCurrMonth As Double, mValCurrMonth As Double, mValPendingCurrMonth As Double
    
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            GridSales.TextMatrix(i, 1) = "Total"
            GridSales.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(0)) = True, 0, mRs.Fields(0))
            GridSales.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
            GridSales.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
            GridSales.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
'            mQty = mQty + mRs.Fields(0)
'            mVal = mVal + mRs.Fields(1)
'            mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(2)
'            mValCurrMonth = mValCurrMonth + mRs.Fields(3)
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            
            GridSales.Row = i
            GridSales.Col = 1
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            
            GridSales.Row = i
            GridSales.Col = 2
            GridSales.CellBackColor = &H8000000F
            GridSales.CellFontBold = True
            GridSales.Row = i
            GridSales.Col = 3
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            GridSales.Row = i
            GridSales.Col = 4
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            GridSales.Row = i
            GridSales.Col = 5
            GridSales.CellFontBold = True
            GridSales.CellBackColor = &H8000000F
            
            i = i + 1
            GridSales.Rows = GridSales.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    'GridSales.ColWidth(0) = 0
    'GridSales.FixedRows = 2
    'Dim n As Integer, m As Integer
    For n = 1 To GridSales.Cols - 1
        GridSales.ColWidth(n) = 1700
        m = m + 1300
    Next

    GridSales.Height = GridSales.Rows * 450
    For n = 1 To 4
        GridSales.Col = n
        GridSales.Row = i
        GridSales.CellAlignment = flexAlignRightBottom
        GridSales.CellFontBold = True
        GridSales.CellFontSize = 9
    Next
    Dim Y As Integer
    For n = 3 To 3
        For Y = 1 To GridSales.Cols - 1
            GridSales.Col = Y
            GridSales.Row = n
            GridSales.CellBackColor = vbWhite
        Next
    Next
    GridSales.TextMatrix(3, 1) = "IMPORT & DOMESTIC"
    GridSales.TextMatrix(3, 2) = "IMPORT & DOMESTIC"
    GridSales.TextMatrix(3, 3) = "IMPORT & DOMESTIC"
    GridSales.TextMatrix(3, 4) = "IMPORT & DOMESTIC"
    GridSales.TextMatrix(3, 5) = "IMPORT & DOMESTIC"
    GridSales.Col = 1
    GridSales.Row = 3
    GridSales.CellAlignment = flexAlignCenterTop
    GridSales.CellBackColor = vbGreen
    GridSales.CellFontBold = True
    GridSales.MergeCells = flexMergeFree
    GridSales.MergeRow(3) = True
   
    GridSales.Row = 1
    GridSales.Col = 1
    GridSales.CellBackColor = &HC0FFC0
    GridSales.CellFontBold = True
            
    GridSales.Rows = GridSales.Rows - 1
    
    
 'Productwise Pending OA
   ' GridOAProd.Top = GridSales.Height - 1150
    
    mYearCode = GetYearCode(Now)
    
   ' mOAtype = ReadFile1(App.Path + "\TfatOAType.inf")
    
    
    GridOAProd.Cols = 8
    GridOAProd.Rows = 4
    GridOAProd.Width = frmmain.Width - 600
    For i = 1 To 5
        GridOAProd.Col = i
        GridOAProd.Row = 1
        GridOAProd.CellBackColor = vbWhite
    Next
    
    
    For i = 1 To GridOAProd.Cols - 1
        GridOAProd.Col = i
        GridOAProd.Row = 2
        GridOAProd.CellForeColor = vbBlack
    Next
    
    
    GridOAProd.Rows = GridOAProd.Rows + 1
    
    GridOAProd.FixedRows = 1
    GridOAProd.GridLinesFixed = flexGridNone
    
    
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in ('SDR','SIR','SII','PDI','PDW','MRI','MRP')  And  Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "'  Group By Code"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    
    GridOAProd.Width = frmmain.Width - 600
        
    
    
    i = 1
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    GridOAProd.Rows = 2
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOAProd.TextMatrix(i, 1) = mRs.Fields(0)
                GridOAProd.TextMatrix(i, 2) = mRs.Fields(1)
                GridOAProd.TextMatrix(i, 3) = mRs.Fields(2)
                GridOAProd.TextMatrix(i, 4) = mRs.Fields(3)
                 GridOAProd.TextMatrix(i, 5) = mRs.Fields(4)
                mQty = mQty + mRs.Fields(1)
                mVal = mVal + mRs.Fields(2)
                mQtyCurrMonth = mQtyCurrMonth + mRs.Fields(3)
                mValCurrMonth = mValCurrMonth + mRs.Fields(4)
                GridOAProd.Col = 1
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 2
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 3
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 4
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
                GridOAProd.Col = 5
                GridOAProd.Row = i
                GridOAProd.BackColor = vbWhite
            
                i = i + 1
                GridOAProd.Rows = GridOAProd.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    m = 0
    For n = 1 To GridOAProd.Cols - 1
        GridOAProd.ColWidth(n) = 1700
        m = m + 1300
    Next
    
    
    'Import
    
    GridOA.Rows = GridOA.Rows + 1
    
    GridOA.FixedRows = 1
    GridOA.GridLinesFixed = flexGridNone
    
    GridOA.Cols = 6
    GridOA.Rows = 4
    GridOA.FixedRows = 3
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
    
    GridOA.Width = frmmain.Width - 600
'    gridOa.Top = picSales.Top - 1000
        
   ' Dim i As Integer
    
    
    For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 1
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellBackColor = &HC0FFC0
        GridOA.CellFontSize = 9
    Next
    
    GridOA.TextMatrix(1, 2) = "CURRENT YEAR"
    GridOA.TextMatrix(1, 3) = "CURRENT YEAR"
    'gridOa.TextMatrix(1, 4) = "CURRENT YEAR"
    'gridOa.TextMatrix(1, 5) = "CURRENT YEAR"
    GridOA.Col = 2
    GridOA.Row = 1
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    GridOA.CellBackColor = &HC0FFC0
    
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(1) = True
    
    
    GridOA.TextMatrix(2, 1) = " "
    GridOA.TextMatrix(2, 2) = "Qty"
    GridOA.TextMatrix(2, 3) = "Value"
    
    GridOA.TextMatrix(2, 4) = "Qty"
    GridOA.TextMatrix(2, 5) = "Value"
    
    'gridOa.TextMatrix(1, 6) = "CURRENT MONTH"
    'gridOa.TextMatrix(1, 7) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 4) = "CURRENT MONTH"
    GridOA.TextMatrix(1, 5) = "CURRENT MONTH"
    GridOA.Col = 4
    GridOA.Row = 1
    GridOA.CellForeColor = vbBlack
    GridOA.CellFontBold = True
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(1) = True
  
    
    For i = 1 To GridOA.Cols - 1
        GridOA.Col = i
        GridOA.Row = 2
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 8
        GridOA.CellForeColor = vbBlack
        GridOA.CellBackColor = &HC0FFC0
    Next
    
    
    GridOA.Rows = GridOA.Rows + 1
    
    GridOA.TextMatrix(3, 1) = "IMPORT PO"
    GridOA.TextMatrix(3, 2) = "IMPORT PO"
    GridOA.TextMatrix(3, 3) = "IMPORT PO"
    GridOA.TextMatrix(3, 4) = "IMPORT PO"
    GridOA.TextMatrix(3, 5) = "IMPORT PO"
    GridOA.CellForeColor = vbBlack
    GridOA.CellBackColor = vbGreen
    GridOA.CellFontBold = True
    GridOA.CellAlignment = vbCenter
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(3) = True
    
    GridOA.FixedRows = 1
    GridOA.GridLinesFixed = flexGridNone
    
     For i = 1 To 5
        GridOA.Col = i
        GridOA.Row = 3
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
    Next
     
    
    
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in ('MRP','PDW','SII','SIR')  And  Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "'  Group By Code"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    
    GridOA.Width = frmmain.Width - 600
        
    
    
    i = 4
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    'GridOA.Rows = 2
    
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
                GridOA.Col = 1
                GridOA.Row = i
                GridOA.BackColor = vbWhite
                GridOA.Col = 2
                GridOA.Row = i
                GridOA.BackColor = vbWhite
                GridOA.Col = 3
                GridOA.Row = i
                GridOA.BackColor = vbWhite
                GridOA.Col = 4
                GridOA.Row = i
                GridOA.BackColor = vbWhite
                GridOA.Col = 5
                GridOA.Row = i
                GridOA.BackColor = vbWhite
            
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    
   'Domestic
   
    mStr = "Select Code,Round(Sum(Qty),0) as Qty,Round(Sum(Qty*rate),0) as Value ,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty Else 0 End),0) as CurrmnthQty,Round(Sum(Case When month(Docdate) = Month(getdate()) Then Qty*rate Else 0 End),0) as CurrmnthAmt From Ordersstk Where Branch='HO' And  Type in  ('MRI','PDI','SDR')  And  Cancflag =0 And closeflag =0 And Subtype ='OP' And YearCode='" + mYearCode + "'  Group By Code"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    
    GridOA.ColWidth(0) = 1600
    GridOA.RowHeight(0) = 450
    GridOA.GridLinesFixed = flexGridNone
    
    GridOA.Width = frmmain.Width - 600
        
    
    
    i = GridOA.Rows - 1
    GridOA.TextMatrix(i, 1) = "DOMESTIC PO"
    GridOA.TextMatrix(i, 2) = "DOMESTIC PO"
    GridOA.TextMatrix(i, 3) = "DOMESTIC PO"
    GridOA.TextMatrix(i, 4) = "DOMESTIC PO"
    GridOA.TextMatrix(i, 5) = "DOMESTIC PO"
    GridOA.MergeCells = flexMergeFree
    GridOA.MergeRow(i) = True
    
    
    
    GridOA.FixedRows = 1
    GridOA.GridLinesFixed = flexGridNone
    
     For m = 1 To 5
        GridOA.Col = m
        GridOA.Row = i
        GridOA.CellAlignment = flexAlignCenterTop
        GridOA.CellBackColor = vbGreen
        GridOA.CellFontBold = True
        GridOA.CellFontSize = 9
    Next
     
    mQty = 0: mPending = 0: mVal = 0: mValPending = 0
    mQtyCurrMonth = 0
    mValCurrMonth = 0
    mPendingCurrMonth = 0
    mValPendingCurrMonth = 0
            
    'GridOA.Rows = 2
    GridOA.Rows = GridOA.Rows + 1
    i = GridOA.Rows - 1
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
                GridOA.Col = 1
                GridOA.Row = i
                GridOA.BackColor = vbWhite
                GridOA.Col = 2
                GridOA.Row = i
                GridOA.BackColor = vbWhite
                GridOA.Col = 3
                GridOA.Row = i
                GridOA.BackColor = vbWhite
                GridOA.Col = 4
                GridOA.Row = i
                GridOA.BackColor = vbWhite
                GridOA.Col = 5
                GridOA.Row = i
                GridOA.BackColor = vbWhite
            
                i = i + 1
                GridOA.Rows = GridOA.Rows + 1
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    m = 0
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1300
    Next
    GridOAProd.Height = GridOAProd.Rows * 450
    GridOA.ColWidth(0) = 400
    GridSales.Visible = True
    GridSales.ColWidth(0) = 0
    GridOAProd.ColWidth(0) = 0
    GridSales.Left = CmdOABook.Width + 500
    GridSales.Height = GridSales.Rows * 450
    GridOAProd.Left = GridSales.Left
    GridOAProd.Top = GridSales.Height - (450)
    GridOAProd.Cols = GridOAProd.Cols - 2
    GridOA.Left = 11760
    '11760
    GridOA.Left = GridOA.Left - 300
    GridOA.Width = GridOA.Width + 500
End Sub

Private Sub Form_Load()
    Dim mStr As String, mRs As New ADODB.Recordset
    Dim mYearCode As String
    mYearCode = GetYearCode(Now)
    
  '  PicPurch.Visible = False
  '  picSales.Visible = False
    
    'mStr = "Select Code,xOd,xThk,xlength,xgrade,xSpec,xNoi,xWfi,xRadius,Round(Sum(Qty),2) as Qty,0 as Value , Round(Sum(Pending),0) as Pending, 0 as [Pending Amt] From INdentstk Where Pending>0 And Cancflag =0 And closeflag =0 And Subtype ='IP' And Docdate>='01-Apr-2016' And Code in ('SSPS','SSTS','SSUS','SSBS') group By code,xOd,xThk,xlength,xgrade,xSpec,xNoi,xWfi,xRadius"
   ' PicPurch.Width = frmmain.Width
    'picSales.Width = frmmain.Width
   ' CmdSales_Click
   Me.Height = frmmain.Height
   CmdOABook_Click
  
   
    'PicPurch.Left = 0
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
    If GridOA.TextMatrix(GridOA.RowSel, 0) = "-" Or GridOA.TextMatrix(GridOA.RowSel, 0) = "+" Then
        Dim i As Integer, r As Integer
        r = GridOA.MouseRow
        If r < 1 Then Exit Sub
        
        While r > 0 And GridOA.TextArray(r * GridOA.Cols) = ""
                r = r - 1
        Wend
        
        If GridOA.TextArray(r * GridOA.Cols) = "-" Then
                GridOA.TextArray(r * GridOA.Cols) = "+"
        Else
                GridOA.TextArray(r * GridOA.Cols) = "-"
        End If
        
        r = r + 1
        If GridOA.RowHeight(r) = 0 Then
                Do While GridOA.TextArray(r * GridOA.Cols) = ""
                    GridOA.RowHeight(r) = -1
                    r = r + 1
                    If r >= GridOA.Rows Then Exit Do
                Loop
        Else
                Do While GridOA.TextArray(r * GridOA.Cols) = ""
                    GridOA.RowHeight(r) = 0
                    r = r + 1
                    If r >= GridOA.Rows Then Exit Do
                Loop
        End If
    End If
 End Sub

Private Sub GridOAProd_Click()
    If GridOAProd.TextMatrix(GridOAProd.RowSel, GridOAProd.ColSel) = "Total" Then
        GridOAProd.Height = 7 * 500
        GridOAProd.Top = GridSales.Height
        Grid.Top = GridSales.Height + GridOAProd.Height
        GridOAProd.TextMatrix(GridOAProd.RowSel, GridOAProd.ColSel) = "Total - "
    ElseIf GridOAProd.TextMatrix(GridOAProd.RowSel, GridOAProd.ColSel) = "Total - " Then
        GridOAProd.TextMatrix(GridOAProd.RowSel, GridOAProd.ColSel) = "Total"
        GridOAProd.Height = GridOAProd.Rows * 500
        GridOAProd.Top = GridSales.Height
        Grid.Top = GridSales.Height + GridOAProd.Height
    End If
End Sub

Private Sub GridSales_Click()
'    If GridSales.TextMatrix(GridSales.RowSel, GridSales.ColSel) = "Total" Then
'        GridSales.Height = 7 * 500
'        GridOAProd.Top = GridSales.Height + 500
'        GridSales.TextMatrix(GridSales.RowSel, GridSales.ColSel) = "Total - "
'    ElseIf GridSales.TextMatrix(GridSales.RowSel, GridSales.ColSel) = "Total - " Then
'        GridSales.TextMatrix(GridSales.RowSel, GridSales.ColSel) = "Total"
'        GridSales.Height = GridSales.Rows * 500
'        GridOAProd.Top = GridSales.Height + 500
'    End If
End Sub
Private Function GetPending3261()
'32
    Dim mOAType As String
    mOAType = ReadFile1(App.Path + "\TfatOaType.inf")
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "Select Ordersstk.xOd ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1  And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') Group By Xod"
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select ' ',Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAmt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=32.00"
    Dim mRs As New ADODB.Recordset
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 450
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    i = 32
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "32 And Below"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            mRs.MoveNext
        Loop
        
    End If
    mRs.Close
    '61
    If FindValue("select isnull(name,'') from sysobjects Where Name ='TmpTableOD'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpTableOD"
    End If
    mStr = "   Select Ordersstk.xOd ,   Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt," _
         & "  Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending) Else 0 End),0) as CurrmonthTot, " _
        & " Round(Sum(Case When Month(Ordersstk.Docdate) = Month(Getdate()) Then Abs(Pending*rate) Else 0 End),0) as CurrMonamt " _
         & "  Into TmpTableOD FROM Ordersstk  Inner Join Doctypes On Doctypes.Code = Ordersstk.Type And Doctypes.Branch = Ordersstk.Branch " _
        & " Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
         & "  And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
         & "   Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0) " _
         & " And Ordersstk.DocDate Between '01-Apr-2010' And  '" + Format(Now, "DD-MMM-YYYY") + "' " _
         & "  And Ordersstk.Type+'-'+Doctypes.Name IN (" + mOAType + ")  And Pending> 1  And  Ordersstk.Code in ('SSPS','SSTS','SSUS','SSBS','S.S. ROUND BAR','S.S.R.Bar') Group By Xod"
    CnnDatabase.Execute mStr
    CnnDatabase.Execute "Delete From TmpTableOD Where ISNUMERIC(xod) = 0"
    CnnDatabase.Execute "Delete From TmpTableOD Where xOd = ''"
    mStr = "Select ' ',Sum(PendingQty) as PendingQty,Sum(PendingOAAMt) as PendingOAAmt,SUm(CurrmonthTot) as CurrmonthTot,Sum(CurrMonamt) as CurrMonamt From TmpTableOd Where isnull(cast(xod as money),0) <=61.00"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    GridOAProd.ColWidth(0) = 1600
    GridOAProd.RowHeight(0) = 300
    GridOAProd.GridLinesFixed = flexGridNone
    GridOAProd.Width = frmmain.Width - 600
    i = 33
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
                GridOA.TextMatrix(i, 1) = "61 And Below"
                GridOA.TextMatrix(i, 2) = IIf(IsNull(mRs.Fields(1)) = True, 0, mRs.Fields(1))
                GridOA.TextMatrix(i, 3) = IIf(IsNull(mRs.Fields(2)) = True, 0, mRs.Fields(2))
                GridOA.TextMatrix(i, 4) = IIf(IsNull(mRs.Fields(3)) = True, 0, mRs.Fields(3))
                GridOA.TextMatrix(i, 5) = IIf(IsNull(mRs.Fields(4)) = True, 0, mRs.Fields(4))
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    For n = 1 To GridOA.Cols - 1
        GridOA.ColWidth(n) = 1700
        m = m + 1700
    Next
    GridOA.Width = m:    GridOA.Height = GridOA.Rows * 500:    GridOA.Top = 0:    GridSales.Top = 0:    GridOAProd.Top = GridSales.Height:    GridOA.Left = CmdOABook.Width + 500:    GridSales.ColWidth(0) = 0:    GridOA.ColWidth(0) = 0:    GridSales.Left = GridOA.Width + (CmdOABook.Width * 2)
    GridOAProd.Left = GridOA.Width + (CmdOABook.Width * 2):    GridOAProd.Rows = 16:    GridOAProd.Top = GridSales.Height - 950:    GridSales.Height = GridSales.Rows * 450: GridSales.FixedRows = 1:   GridOA.Rows = 34:    GridOAProd.ColWidth(0) = 0:    GridOAProd.Left = GridSales.Left
End Function
