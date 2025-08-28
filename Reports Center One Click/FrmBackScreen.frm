VERSION 5.00
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCHRT20.OCX"
Begin VB.Form FrmBackScreen 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   ClientHeight    =   7455
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11445
   Enabled         =   0   'False
   LinkTopic       =   "Form3"
   MDIChild        =   -1  'True
   ScaleHeight     =   7455
   ScaleWidth      =   11445
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtTime 
      Height          =   405
      Left            =   11880
      TabIndex        =   4
      Top             =   8880
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   12240
      Top             =   8280
   End
   Begin MSChart20Lib.MSChart ChartWeekly 
      Height          =   4815
      Left            =   3840
      OleObjectBlob   =   "FrmBackScreen.frx":0000
      TabIndex        =   1
      Top             =   120
      Width           =   3615
   End
   Begin MSChart20Lib.MSChart ChartMonthly 
      Height          =   4815
      Left            =   0
      OleObjectBlob   =   "FrmBackScreen.frx":1A38
      TabIndex        =   0
      Top             =   120
      Width           =   3735
   End
   Begin MSChart20Lib.MSChart ChartLastWeek 
      Height          =   4815
      Left            =   7560
      OleObjectBlob   =   "FrmBackScreen.frx":32E6
      TabIndex        =   2
      Top             =   120
      Width           =   3615
   End
   Begin MSChart20Lib.MSChart ChartToday 
      Height          =   2535
      Left            =   0
      OleObjectBlob   =   "FrmBackScreen.frx":4D03
      TabIndex        =   3
      Top             =   5040
      Width           =   11175
   End
End
Attribute VB_Name = "FrmBackScreen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mBillAmtVar As String, mAmtVar As String, mrSalesTable As String
    Dim i As Integer
    
Private Sub Form_Activate()
   ' UpdateGraph
End Sub

Public Sub UpdateGraph()
    Dim rsGraph As New ADODB.Recordset, mStr As String
    
    'Monthly Sales
    mStr = "Select " _
        & "Sum(Case when Month(DocDate)=4 then BillAmount else 0 end) as [Apr]," _
        & "Sum(Case when Month(DocDate)=5 then BillAmount else 0 end) as [May]," _
        & "Sum(Case when Month(DocDate)=6 then BillAmount else 0 end) as [Jun]," _
        & "Sum(Case when Month(DocDate)=7 then BillAmount else 0 end) as [Jul]," _
        & "Sum(Case when Month(DocDate)=8 then BillAmount else 0 end) as [Aug]," _
        & "Sum(Case when Month(DocDate)=9 then BillAmount else 0 end) as [Sep]," _
        & "Sum(Case when Month(DocDate)=10 then BillAmount else 0 end) as [oct]," _
        & "Sum(Case when Month(DocDate)=11 then BillAmount else 0 end) as [Nov]," _
        & "Sum(Case when Month(DocDate)=12 then BillAmount else 0 end) as [Dec]," _
        & "Sum(Case when Month(DocDate)=1 then BillAmount else 0 end) as [Jan]," _
        & "Sum(Case when Month(DocDate)=2 then BillAmount else 0 end) as [Feb]," _
        & "Sum(Case when Month(DocDate)=3 then BillAmount else 0 end) as [Mar]" _
        & " From Sales Where YearCode='" + gYearCode + "'"
    OpenRsView rsGraph, , , , mStr
    If rsGraph.EOF = False Then
        ChartMonthly.Title = "Current Year Total Sales : " + CStr(FindValue("Select IsNull(Sum(BillAmount),0) from Sales where YearCode='" + gYearCode + "'"))
        Set ChartMonthly.DataSource = rsGraph
        For i = 0 To rsGraph.Fields.Count - 1
            ChartMonthly.Column = i + 1
            ChartMonthly.ColumnLabel = rsGraph.Fields(i).Name
        Next
    Else
        ChartMonthly.ColumnCount = 0
        ChartMonthly.RowCount = 0
    End If
    rsGraph.Close
    
    'Weekly Sales
    Dim mWkDate(7) As String, mWkStartDate As String
    mWkStartDate = FindValue("select dateadd(d,-datepart(dw,'" + MMddYY(gActiveDate) + "')+1,'" + MMddYY(gActiveDate) + "')")
    For i = 0 To 6
        mWkDate(i) = MMddYY(DateAdd("d", i, mWkStartDate))
    Next
    mStr = "Select " _
        & "Sum(Case when DocDate='" + mWkDate(0) + "' then BillAmount else 0 end) as [" + WeekdayName(1) + "]," _
        & "Sum(Case when DocDate='" + mWkDate(1) + "' then BillAmount else 0 end) as [" + WeekdayName(2) + "]," _
        & "Sum(Case when DocDate='" + mWkDate(2) + "'  then BillAmount else 0 end) as [" + WeekdayName(3) + "]," _
        & "Sum(Case when DocDate='" + mWkDate(3) + "'  then BillAmount else 0 end) as [" + WeekdayName(4) + "]," _
        & "Sum(Case when DocDate='" + mWkDate(4) + "' then BillAmount else 0 end) as [" + WeekdayName(5) + "]," _
        & "Sum(Case when DocDate='" + mWkDate(5) + "' then BillAmount else 0 end) as [" + WeekdayName(6) + "]," _
        & "Sum(Case when DocDate='" + mWkDate(6) + "' then BillAmount else 0 end) as [" + WeekdayName(7) + "]" _
        & " From Sales Where YearCode='" + gYearCode + "' And (DocDate Between '" + mWkDate(0) + "' And '" + mWkDate(6) + "')"
    OpenRsView rsGraph, , , , mStr
    If rsGraph.EOF = False Then
        Set ChartWeekly.DataSource = rsGraph
        ChartWeekly.Title = "Current Week Sales  : " + CStr(FindValue("Select IsNull(BillAmount,0) From Sales Where YearCode='" + gYearCode + "' And (DocDate Between '" + mWkDate(0) + "' And '" + mWkDate(6) + "')"))
        For i = 0 To rsGraph.Fields.Count - 1
            ChartWeekly.Column = i + 1
            ChartWeekly.ColumnLabel = rsGraph.Fields(i).Name
        Next
    Else
        ChartWeekly.ColumnCount = 0
    End If
    rsGraph.Close
    
    'Last Week Sales
    Dim mWkDate1(7) As String, mWkStartDate1 As String
    mWkStartDate1 = DateAdd("d", -7, mWkStartDate)
    For i = 0 To 6
        mWkDate1(i) = MMddYY(DateAdd("d", i, mWkStartDate1))
    Next
    mStr = "Select " _
        & "Sum(Case when DocDate='" + mWkDate1(0) + "' then BillAmount else 0 end) as [" + WeekdayName(1) + "]," _
        & "Sum(Case when DocDate='" + mWkDate1(1) + "' then BillAmount else 0 end) as [" + WeekdayName(2) + "]," _
        & "Sum(Case when DocDate='" + mWkDate1(2) + "'  then BillAmount else 0 end) as [" + WeekdayName(3) + "]," _
        & "Sum(Case when DocDate='" + mWkDate1(3) + "'  then BillAmount else 0 end) as [" + WeekdayName(4) + "]," _
        & "Sum(Case when DocDate='" + mWkDate1(4) + "' then BillAmount else 0 end) as [" + WeekdayName(5) + "]," _
        & "Sum(Case when DocDate='" + mWkDate1(5) + "' then BillAmount else 0 end) as [" + WeekdayName(6) + "]," _
        & "Sum(Case when DocDate='" + mWkDate1(6) + "' then BillAmount else 0 end) as [" + WeekdayName(7) + "]" _
        & " From Sales Where YearCode='" + gYearCode + "' And (DocDate Between '" + mWkDate1(0) + "' And '" + mWkDate1(6) + "')"
    OpenRsView rsGraph, , , , mStr
    If rsGraph.EOF = False Then
        Set ChartLastWeek.DataSource = rsGraph
        ChartLastWeek.Title = "Last Week Sales : " + CStr(FindValue("Select IsNull(BillAmount,0) From Sales Where YearCode='" + gYearCode + "' And (DocDate Between '" + mWkDate1(0) + "' And '" + mWkDate1(6) + "')"))
        For i = 0 To rsGraph.Fields.Count - 1
            ChartWeekly.Column = i + 1
            ChartWeekly.ColumnLabel = rsGraph.Fields(i).Name
        Next
    Else
        ChartLastWeek.ColumnCount = 0
    End If
    rsGraph.Close
    
    'Today's Sales
    mWkStartDate1 = DateAdd("d", -7, mWkStartDate)
    For i = 0 To 6
        mWkDate1(i) = MMddYY(DateAdd("d", i, mWkStartDate1))
    Next
    mStr = "Select " _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0000' and '0100' then BillAmount else 0 end) as [1]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0101' and '0200' then BillAmount else 0 end) as [2]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0201' and '0300' then BillAmount else 0 end) as [3]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0301' and '0400' then BillAmount else 0 end) as [4]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0401' and '0500' then BillAmount else 0 end) as [5]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0501' and '0600' then BillAmount else 0 end) as [6]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0601' and '0700' then BillAmount else 0 end) as [7]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0701' and '0800' then BillAmount else 0 end) as [8]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0801' and '0900' then BillAmount else 0 end) as [9]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '0901' and '1000' then BillAmount else 0 end) as [10]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1001' and '1100' then BillAmount else 0 end) as [11]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1101' and '1200' then BillAmount else 0 end) as [12]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1201' and '1300' then BillAmount else 0 end) as [13]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1301' and '1400' then BillAmount else 0 end) as [14]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1401' and '1500' then BillAmount else 0 end) as [15]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1501' and '1600' then BillAmount else 0 end) as [16]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1601' and '1700' then BillAmount else 0 end) as [17],"
    mStr = mStr _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1701' and '1800' then BillAmount else 0 end) as [18]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1801' and '1900' then BillAmount else 0 end) as [19]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '1901' and '2000' then BillAmount else 0 end) as [20]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '2001' and '2100' then BillAmount else 0 end) as [21]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '2101' and '2200' then BillAmount else 0 end) as [22]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '2201' and '2300' then BillAmount else 0 end) as [23]," _
        & "Sum(Case when substring(convert(varchar(20),touchvalue),9,4) between '2301' and '2400' then BillAmount else 0 end) as [24]" _
        & " From Sales Where YearCode='" + gYearCode + "' And DocDate='" + MMddYY(gActiveDate) + "'"
    OpenRsView rsGraph, , , , mStr
    If rsGraph.EOF = False Then
        Set ChartToday.DataSource = rsGraph
        ChartToday.Title = "Today's Hourly Sales : " + Str(FindValue("Select IsNull(sum(BillAmount),0) From Sales Where YearCode='" + gYearCode + "' And DocDate='" + MMddYY(gActiveDate) + "'"))
        For i = 0 To rsGraph.Fields.Count - 1
            ChartToday.Column = i + 1
            ChartToday.ColumnLabel = rsGraph.Fields(i).Name
        Next
    Else
        ChartToday.ColumnCount = 0
    End If
    rsGraph.Close
End Sub

Private Sub Form_Load()
    Me.Height = FrmMain.StatusBar.Top - 100
    Me.Width = FrmMain.Width - 200
    ChartMonthly.Height = Round(Me.Height * 65 / 100, 0)
    ChartMonthly.Width = Round(Me.Width * 30 / 100, 0)
    
    ChartLastWeek.Move ChartMonthly.Left + ChartMonthly.Width + 100, ChartMonthly.Top, ChartMonthly.Width, ChartMonthly.Height
    ChartWeekly.Move ChartLastWeek.Left + ChartLastWeek.Width + 100, ChartMonthly.Top, ChartMonthly.Width, ChartMonthly.Height
    
    ChartToday.Height = (Me.Height * 32 / 100) - 100
    ChartToday.Top = ChartMonthly.Top + ChartMonthly.Height
    ChartToday.Width = Me.Width - 100
    
  '  If gVer = "R" Then
        mBillAmtVar = "BillAmount"
  '  ElseIf gVer = "T" Then
  '  End If
    
        
    
End Sub

Private Sub Timer1_Timer()
    txtTime.Text = Time
    'If Mid(txtTime.Text, 5, 4) = "0:01" Then UpdateGraph
End Sub
