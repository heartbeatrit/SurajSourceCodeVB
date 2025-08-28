VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form FrmOA 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5100
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   Picture         =   "FrmOA.frx":0000
   ScaleHeight     =   3600
   ScaleWidth      =   5100
   StartUpPosition =   3  'Windows Default
   Begin ProjetXPButton.XPButton CmdReport 
      Height          =   495
      Left            =   2880
      TabIndex        =   0
      Top             =   2760
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   873
      Caption         =   "&Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComCtl2.DTPicker EndDate 
      Height          =   375
      Left            =   2880
      TabIndex        =   1
      Top             =   2040
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      OLEDropMode     =   1
      Format          =   38862849
      CurrentDate     =   40157
   End
   Begin VB.Image Image1 
      Height          =   1110
      Left            =   0
      Picture         =   "FrmOA.frx":15F942
      Top             =   0
      Width           =   3360
   End
   Begin VB.Image Image2 
      Height          =   450
      Left            =   3240
      Picture         =   "FrmOA.frx":166C9B
      Top             =   600
      Width           =   1800
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "AS ON DATE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1440
      TabIndex        =   2
      Top             =   2040
      Width           =   1335
   End
End
Attribute VB_Name = "FrmOA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mGroup As String, mstore As String
    Dim mitemcode As String, i As Double
    Dim mbranch As String, myearcode As String
    Dim mrow As Double, mrowsel As Integer
    Dim mstdate As String, meddate As String
    Public cnt As New ADODB.Connection
    Public stSQL As String
    Public oExcel As New Application
    Public oBook As Workbook
    Public oSheet As Worksheet, Osheet2 As Worksheet
    Public rnStart As Range
    Public stADO As String, AddonRate As String
'Dim meddate As String
Private Sub CmdReport_Click()
   Dim oExcel As Object
    Dim oBook As Object
    Dim ActiveSheet As Object
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mval As Double, mqty As Double, mtotval As Double
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mDay As Integer, mdaydiff As Integer
    Dim mtot(7) As Currency
    Set oExcel = CreateObject("Excel.Application")
    oExcel.Visible = True
    Set oBook = oExcel.Workbooks.Add
    Set oSheet = oBook.Worksheets(1)
    'mstdate = Format(FromDate.Value, "dd-mmm-yyyy")
    meddate = Format(EndDate.Value, "dd-mmm-yyyy")
    Reportgenerate
End Sub

Private Sub Form_Load()
    EndDate.Value = Now
End Sub
Private Function Reportgenerate()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    
    If findvalue("select name from sysobjects where name='TmpReportOA'") <> "" Then cnnData.Execute "drop table TmpReportOA"
    If findvalue("select name from sysobjects where name='TmpReportPO'") <> "" Then cnnData.Execute "drop table TmpReportPO"
    If findvalue("select name from sysobjects where name='TmpReportPO1'") <> "" Then cnnData.Execute "drop table TmpReportPO1"
    mrow = 2
    oSheet.Cells(mrow, 1) = "Suraj Limited - Ahmedabad"
    oSheet.Cells.Font.Size = 14
    oSheet.Cells.Font.Bold = True
     
    oSheet.Cells(mrow, 3) = "Date :- "
    oSheet.Cells(mrow, 4) = Format(EndDate.Value, "DD/MM/YYYY")
    oSheet.Cells.Font.Size = 14
    oSheet.Cells.Font.Bold = True
    
    
    oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
    oSheet.Rows.Cells(1, 1).VerticalAlignment = xlCenter
    
    mrow = mrow + 2
    
    oSheet.Cells(6, 1) = "                      ABOVE 42                                        "
    oSheet.Range("A6:K6").Merge (True)
    'oSheet.Cells(mrow, 1).ColumnWidth = 20.22
    oSheet.Cells.Font.Size = 14
    'oSheet.Cells.Font.Bold = True
    Dim mstr As String
    Dim mTypeOA As String
    mTypeOA = ReadFile(App.Path + "\SalesOrderReportType.Inf")
    
    mstr = "Select YearCode+Type+Prefix+Sno+Srl as Link,xGrade,xod as OD,Round(Cast(Sum(Qty) as Money),3) as Qty,Cast(Sum(Qty*Rate) as Money) as Amt,Rate," _
            & " Round(Cast(Sum(Pending) as Money),3)  as Pending into TmpReportOA From ORdersstk where Branch='HO' and SUbtype='OS' And Docdate>'01-Apr-2010' And Docdate<= '" + Format(meddate, "DD-MMM-YYYY") + "' and CloseFlag=0 and Cancflag=0 and xGrade<>'' " _
            & " and type in (" + mTypeOA + ") Group By Rate,xGrade,xod,Yearcode+Type+Prefix+Sno+Srl "

    cnnData.Execute mstr
    
   ' mstr = "Update TmpReportOA Set Pending=Qty-Isnull((Select isnull(Sum(Abs(Qty)),0) from Stock S Where Branch='HO' and Subtype='OC' and ordNumber=TmpReportOA.Link),0)"
   ' cnnData.Execute mstr
    
    Dim mGradeType As String
    mGradeType = ReadFile(App.Path + "\Grade304L.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportOA Set xGrade = '304L' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\Grade316L.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportOA Set xGrade = '316L' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\Grade321L.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportOA Set xGrade = '321L' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\Grade310S.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportOA Set xGrade = '310S' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\GradeTP-410.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportOA Set xGrade = 'TP-410' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\GradeS32205.Inf")
    If mGradeType <> "" Or mGradeType <> " " Then
        mstr = "Update TmpReportOA Set xGrade = 'S32205' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\Grade317L.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportOA Set xGrade = '317L' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    
    
    
    mstr = "Select xGrade,Round(Sum(Qty),3) as Qty,Round(Sum(Amt),2) as Amt,Round(Sum(Case When Pending<0 then 0 Else Pending End),3) as Pending," _
            & " Round(Sum(Case When Pending<0 then 0 Else Pending End*Rate),2) as PendingAmt From TmpReportOA Where Cast(Case When charindex('*',od)<>0 then Left(od,charindex('*',od)-1) else Replace(OD,'','') end as Money)>42.00 " _
            & " Group By xGrade Having Sum(Case When Pending<0 then 0 Else Pending End)>0.02 order by 1"
    
    mrow = 6 + 2
    Dim mAbc As New ADODB.Recordset
    'oSheet.Cells(mrow, 1) = ""
    'oSheet.Cells(mrow, 2) = ""
    Dim x As Integer, mFixrow As Integer, mFixRow2 As Integer, mFixRowA As String
    x = 2
    mFixrow = mrow
    mFixRowA = "B"
    mFixRow2 = mrow + 1
    mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
    If mAbc.EOF <> True Then
           Do While mAbc.EOF <> True
                oSheet.Cells(mFixrow, x) = mAbc.Fields(0)
                oSheet.Range(oSheet.Cells(mFixrow, x), oSheet.Cells(mFixrow, x + 1)).Merge (True)
                oSheet.Cells(mFixrow, x).HorizontalAlignment = xlCenter
                oSheet.Cells(mFixrow, x).VerticalAlignment = xlCenter
                
               
                
                
                oSheet.Cells(mFixRow2 + 1, 1) = "PENDING OA"
                oSheet.Cells(mFixRow2 + 1, 1).ColumnWidth = 26.86
                oSheet.Cells(mFixRow2 + 1, 1).Font.Bold = False
                
                
                
                oSheet.Cells(mFixRow2, x) = "QTY"
                oSheet.Cells(mFixRow2, x).Font.Bold = False
                
                oSheet.Cells(mFixRow2, x + 1) = "VALUE"
                oSheet.Cells(mFixRow2, x + 1).Font.Bold = False
                
                oSheet.Cells(mFixRow2 + 1, x) = (mAbc!pending)
                oSheet.Cells(mFixRow2 + 1, x).Font.Bold = False
                
                oSheet.Cells(mFixRow2 + 1, x + 1) = mAbc!PendingAmt
                oSheet.Cells(mFixRow2 + 1, x + 1).Font.Bold = False
                x = x + 2
                mAbc.MoveNext
           Loop
    End If
    mAbc.Close
    Dim mletterabc As String
    mletterabc = Split(Cells(10, x).Address, "$")(1)
            oSheet.Range("B10:" & mletterabc & "10").Select
            With Selection
                .NumberFormat = "############0"
            End With
    
    'If findvalue("select name from sysobjects where name='TmpReportOA'") <> "" Then cnnData.Execute "drop table TmpReportOA"
    If findvalue("select name from sysobjects where name='TmpReportPO'") <> "" Then cnnData.Execute "drop table TmpReportPO"
    
                Dim abcx As Integer
                For abcx = 1 To x
                    oSheet.Cells(9, abcx).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(9, abcx).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(9, abcx).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(9, abcx).Borders(xlTop).LineStyle = xlContinuous
                    oSheet.Cells(9, abcx + 1).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(9, abcx + 1).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(9, abcx + 1).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(9, abcx + 1).Borders(xlTop).LineStyle = xlContinuous
                    
                    oSheet.Cells(10, abcx).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(10, abcx).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(10, abcx).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(10, abcx).Borders(xlTop).LineStyle = xlContinuous
                    oSheet.Cells(10, abcx + 1).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(10, abcx + 1).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(10, abcx + 1).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(10, abcx + 1).Borders(xlTop).LineStyle = xlContinuous
                    
                    oSheet.Cells(8, abcx).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(8, abcx).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(8, abcx).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(8, abcx).Borders(xlTop).LineStyle = xlContinuous
                    oSheet.Cells(8, abcx + 1).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(8, abcx + 1).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(8, abcx + 1).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(8, abcx + 1).Borders(xlTop).LineStyle = xlContinuous
                    
                    oSheet.Cells(11, abcx).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(11, abcx).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(11, abcx).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(11, abcx).Borders(xlTop).LineStyle = xlContinuous
                    oSheet.Cells(11, abcx + 1).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(11, abcx + 1).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(11, abcx + 1).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(11, abcx + 1).Borders(xlTop).LineStyle = xlContinuous
                    
                    oSheet.Cells(12, abcx).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(12, abcx).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(12, abcx).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(12, abcx).Borders(xlTop).LineStyle = xlContinuous
                    oSheet.Cells(12, abcx + 1).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(12, abcx + 1).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(12, abcx + 1).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(12, abcx + 1).Borders(xlTop).LineStyle = xlContinuous
                    
                    oSheet.Cells(13, abcx).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(13, abcx).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(13, abcx).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(13, abcx).Borders(xlTop).LineStyle = xlContinuous
                    oSheet.Cells(13, abcx + 1).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(13, abcx + 1).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(13, abcx + 1).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(13, abcx + 1).Borders(xlTop).LineStyle = xlContinuous
                    
                    oSheet.Cells(14, abcx).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(14, abcx).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(14, abcx).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(14, abcx).Borders(xlTop).LineStyle = xlContinuous
                    oSheet.Cells(14, abcx + 1).Borders(xlOutline).LineStyle = xlContinuous
                    oSheet.Cells(14, abcx + 1).Borders(xlBottom).LineStyle = xlContinuous
                    oSheet.Cells(14, abcx + 1).Borders(xlRight).LineStyle = xlContinuous
                    oSheet.Cells(14, abcx + 1).Borders(xlTop).LineStyle = xlContinuous
                Next
    
                
            
    
    
    mstr = "Select   Ordersstk.CRate,Ordersstk.YearCode,Ordersstk.Type,Ordersstk.Prefix,Ordersstk.Srl," _
           & "  Ordersstk.Sno,Ordersstk.Code,Round(Ordersstk.Qty,3) as Qty, Round(Ordersstk.Qty2,3) as Qty2,            Round(Ordersstk.pending,3) as Pending,Round(Orders.Qty,3) as OAQty,Ordersstk.Docdate,Master.Name," _
           & "  0  as RecQty,0 as TrQty,0 as TRAMT ,Ordersstk.DeliveryDate,AddonOP.F040,Case When Pending<0 then 0 else Ordersstk.Pending end*Ordersstk.Rate as Amt,Ordersstk.xOd,Ordersstk.xthk,Ordersstk.xSpec," _
           & "  Ordersstk.xNoi , Ordersstk.xLength, Ordersstk.xWfi, Ordersstk.xGrade             into   TmpReportPO From Ordersstk" _
           & "   Inner Join orders on Orders.Branch = Ordersstk.Branch and  Orders.YearCode = Ordersstk.YearCode and Orders.Type = Ordersstk.Type and" _
           & "  orders.Prefix = Ordersstk.Prefix And orders.Srl = Ordersstk.Srl            Inner Join AddonOP on Orders.Branch = AddonOP.Branch and" _
           & "  orders.YearCode = AddOnOp.YearCode And orders.Type = AddOnOp.Type And orders.Prefix = AddOnOp.Prefix And orders.Srl = AddOnOp.Srl" _
           & "   Inner Join master on Master.Code = Orders.COde    Where Ordersstk.Branch='HO' And Ordersstk.docdate Between '01-Apr-2013' and '" + meddate + "'   and Ordersstk.closeflag=0 and ordersstk.cancflag=0 And Ordersstk.Code ='SSPS'" _
           & "   And Ordersstk.Subtype ='OP' And Ordersstk.Type in ('SII','SIR')   Group By  Ordersstk.Docdate,Ordersstk.YearCode,Ordersstk.Type," _
           & "  Ordersstk.Prefix,            Ordersstk.Srl,Ordersstk.Sno,Ordersstk.Code,Ordersstk.Qty,Ordersstk.Qty2," _
           & "  Ordersstk.pending,Orders.Qty,Ordersstk.Docdate,Master.Name,Ordersstk.DeliveryDate,Ordersstk.Rate," _
           & " AddOnOp.F040,Ordersstk.Docdate,Ordersstk.xOd,Ordersstk.xthk,Ordersstk.xSpec, Ordersstk.xNoi , Ordersstk.xLength, Ordersstk.xWfi, Ordersstk.xGrade, Ordersstk.Crate"
    
    cnnData.Execute mstr
            
            
    mstr = "Update TmpReportPO Set RecQty = Isnull((Select Sum(Qty) from Stock S Where S.Ordnumber = TmpReportPO.YearCode+TmpReportPO.Type+TmpReportPO.Prefix+TmpReportPO.Sno+TmpReportPO.srl And S.Subtype ='IC' and Left(s.Authorise,1)='A' ),0)"
    cnnData.Execute mstr
      
    mstr = "Update TmpReportPO Set TrQty = Isnull((Select Sum(Qty) from Stock S Where S.Ordnumber = TmpReportPO.YearCode+TmpReportPO.Type+TmpReportPO.Prefix+TmpReportPO.Sno+TmpReportPO.srl And S.Subtype ='IC' and Left(s.Authorise,1)='N' ),0)"
     cnnData.Execute mstr
    mstr = "Update TmpReportPO Set TRAMT  = Isnull((Select Sum(Amt) from Stock S Where S.Ordnumber = TmpReportPO.YearCode+TmpReportPO.Type+TmpReportPO.Prefix+TmpReportPO.Sno+TmpReportPO.srl And S.Subtype ='IC' and Left(s.Authorise,1)='N'),0)"
           cnnData.Execute mstr
           
           
           
    Dim z As Integer, y As Integer, mGrade As String, mTotalGrade As String
    Dim mV As String
    z = x
    Dim a As Integer
    For a = 2 To x - 1
        oSheet.Cells(11, 1) = "ELIGIBLE IMPORT"
        oSheet.Cells(11, 1).ColumnWidth = 26.86
        oSheet.Cells(11, 1).Font.Bold = False
        mV = oSheet.Cells(8, a).Value
        If Val(Round(Val(oSheet.Cells(10, a).Value))) <> 0 And mV <> "" Then
                oSheet.Cells(11, a) = Round(Val(oSheet.Cells(10, a).Value) * 135 / 100)
                oSheet.Cells(11, a).Font.Bold = False
                oSheet.Cells(11, a + 1) = Round(Val(oSheet.Cells(10, a + 1).Value) * 86.95 / 100)
                oSheet.Cells(11, a + 1).Font.Bold = False
                
                oSheet.Cells(11, a).Borders(xlOutline).LineStyle = xlContinuous
                oSheet.Cells(11, a).Borders(xlBottom).LineStyle = xlContinuous
                oSheet.Cells(11, a).Borders(xlRight).LineStyle = xlContinuous
                oSheet.Cells(11, a).Borders(xlTop).LineStyle = xlContinuous
                oSheet.Cells(11, a + 1).Borders(xlOutline).LineStyle = xlContinuous
                oSheet.Cells(11, a + 1).Borders(xlBottom).LineStyle = xlContinuous
                oSheet.Cells(11, a + 1).Borders(xlRight).LineStyle = xlContinuous
                oSheet.Cells(11, a + 1).Borders(xlTop).LineStyle = xlContinuous
        End If
    Next
    
    
    mstr = "Select CRate,Srl,Convert(varchar(10),Docdate,103) as Docdate, f040 as F040,Convert(Varchar(10),DeliveryDate,103) as Link, " _
          & "   SUM(Qty) as OQty,SUM(Qty2) as OQty2,SUM(pending) as OPending,OAQty,SUM(recQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(Amt) as PendingAmount,xOd,xthk,xSpec,xNoi,xLength,xWfi,xGrade into TmpReportpo1  from TMpReportPO " _
          & " Group By Srl,f040,OAQty,DeliveryDate,Docdate,xOd,xthk,xSpec,xNoi,xLength,xWfi,xGrade,Crate having (sum(Pending)>0 or   sum(trQty)>0)"
    cnnData.Execute mstr
    
    'Dim mGradeType As String
    mGradeType = ReadFile(App.Path + "\Grade304L.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportPO1 Set xGrade = '304L' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\Grade316L.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportPO1 Set xGrade = '316L' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\Grade321L.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportPO1 Set xGrade = '321L' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\Grade310S.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportPO1 Set xGrade = '310S' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\GradeTP-410.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportPO1 Set xGrade = 'TP-410' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\GradeS32205.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportPO1 Set xGrade = 'S32205' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    mGradeType = ReadFile(App.Path + "\Grade317L.Inf")
    If mGradeType <> "" Then
        mstr = "Update TmpReportPO1 Set xGrade = '317L' Where xGrade in (" + mGradeType + ")"
        cnnData.Execute mstr
    End If
    
    For y = 2 To x - 1
        mGrade = oSheet.Cells(8, y).Value
        mTotalGrade = mTotalGrade + ",'" + mGrade + "'"
        If mGrade <> "" Then
            mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>42.00 and xGrade='" + mGrade + "' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        
            mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
            
            If mAbc.EOF <> True Then
                Do While mAbc.EOF <> True
                        oSheet.Cells(12, 1) = "PENDING PO"
                        oSheet.Cells(12, 1).ColumnWidth = 26.86
                        oSheet.Cells(12, 1).Font.Bold = False
                        If Val(mAbc!opending) > 0 Then
                            oSheet.Cells(12, y) = mAbc!opending
                            oSheet.Cells(12, y).Font.Bold = False
                            oSheet.Cells(12, y + 1) = mAbc!PendingAmount
                            oSheet.Cells(12, y + 1).Font.Bold = False
                        End If
                                oSheet.Cells(12, 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(12, 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(12, 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(12, 1).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(12, y).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(12, y).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(12, y).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(12, y).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(12, y + 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(12, y + 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(12, y + 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(12, y + 1).Borders(xlTop).LineStyle = xlContinuous
        
                        
                        'y = y + 2
                    mAbc.MoveNext
                Loop
            Else
                 'y = y + 2
            End If
            mAbc.Close
        End If
    Next
    
    mletterabc = Split(Cells(12, x).Address, "$")(1)
            oSheet.Range("B12:" & mletterabc & "12").Select
            With Selection
                .NumberFormat = "############0"
            End With
    
    mTotalGrade = Mid(mTotalGrade, 2, Len(mTotalGrade))
    
    
    
        'mstr = " Select xGrade,SUM(Qty) as OQty,SUM(Qty2) as OQty2,SUM(pending) as OPending,SUM(recQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(Amt) as PendingAmount   from TmpReportPO " _
        '& " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>42.00 and xGrade not in (" + mTotalGrade + ") and xgrade<>'' Group By xGrade having (sum(Pending)>0 or   sum(trQty)>0) order by xgrade"
    mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>42.00 and xGrade not in (" + mTotalGrade + ") and xgrade<>'' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
        
        If mAbc.EOF <> True Then
            Do While mAbc.EOF <> True
                    oSheet.Cells(8, x) = mAbc.Fields(0)
                    oSheet.Cells(8, x).ColumnWidth = 26.86
                    oSheet.Cells(8, x).Font.Bold = True
                    oSheet.Cells(9, x) = "QTY"
                    oSheet.Cells(9, x).ColumnWidth = 26.86
                    oSheet.Cells(9, x).Font.Bold = False
                    oSheet.Cells(9, x + 1) = "VALUE"
                    oSheet.Cells(9, x + 1).ColumnWidth = 26.86
                    oSheet.Cells(9, x + 1).Font.Bold = False
                    
                    If Val(mAbc!opending) > 0 Then
                        oSheet.Cells(12, x) = mAbc!opending
                        oSheet.Cells(12, x).Font.Bold = False
                        oSheet.Cells(12, x + 1) = mAbc!PendingAmount
                        oSheet.Cells(12, x + 1).Font.Bold = False
                    End If
                    x = x + 2
                mAbc.MoveNext
            Loop
        Else
             x = x + 2
        End If
        mAbc.Close
    
    
    'Dim b As Integer
    
    
    For y = 2 To x - 1
        mGrade = oSheet.Cells(8, y).Value
        mTotalGrade = mTotalGrade + ",'" + mGrade + "'"
        If mGrade <> "" Then
            mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>42.00 and xGrade='" + mGrade + "' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        
            mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
            
            If mAbc.EOF <> True Then
                Do While mAbc.EOF <> True
                        oSheet.Cells(13, 1) = "PENDING PO IN TRANSIT"
                        oSheet.Cells(13, 1).ColumnWidth = 26.86
                        oSheet.Cells(13, 1).Font.Bold = False
                        If Val(mAbc!trQty) > 0 Then
                            oSheet.Cells(13, y) = mAbc!trQty
                            oSheet.Cells(13, y).Font.Bold = False
                            oSheet.Cells(13, y + 1) = mAbc!TRAmt
                            oSheet.Cells(13, y + 1).Font.Bold = False
                        End If
                                oSheet.Cells(13, 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(13, 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(13, 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(13, 1).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(13, y).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(13, y).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(13, y).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(13, y).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(13, y + 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(13, y + 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(13, y + 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(13, y + 1).Borders(xlTop).LineStyle = xlContinuous
        
                        
                        'y = y + 2
                    mAbc.MoveNext
                Loop
            Else
                 'y = y + 2
            End If
            mAbc.Close
        End If
    Next
    
    mletterabc = Split(Cells(13, x).Address, "$")(1)
            oSheet.Range("B13:" & mletterabc & "13").Select
            With Selection
                .NumberFormat = "############0"
            End With
    
    Dim b As Integer
    
    For b = 2 To x - 2
        oSheet.Cells(14, 1) = "PENDING FOR IMPORT"
        oSheet.Cells(14, 1).ColumnWidth = 26.86
        oSheet.Cells(14, 1).Font.Bold = False
         
        If Val(oSheet.Cells(11, b).Value) <> 0 Or Val(oSheet.Cells(12, b).Value) <> 0 Then
            If oSheet.Cells(11, b).Value <> "" Or oSheet.Cells(12, b).Value <> "" Then
            oSheet.Cells(14, b) = Round(Val(oSheet.Cells(11, b).Value) - Val(oSheet.Cells(12, b).Value) - Val(oSheet.Cells(13, b).Value), 0)
            oSheet.Cells(14, b).Font.Bold = False
            oSheet.Cells(14, b + 1) = Round(Val(oSheet.Cells(11, b + 1).Value) - Val(oSheet.Cells(12, b + 1).Value) - Val(oSheet.Cells(13, b + 1).Value), 0)
            oSheet.Cells(14, b + 1).Font.Bold = False
            End If
        End If
    Next
   Dim abc As Integer
    abc = x
    
    Dim R As Integer, mStringSum As String, mLetter As String, mStringSumAmt As String
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(8, R).Value <> "" Then
            mLetter = Split(Cells(10, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(10)
            mLetter = Split(Cells(10, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(10)
        End If
    Next
    oSheet.Cells(8, x) = "TOTAL"
    oSheet.Cells(9, x) = "QTY"
    oSheet.Cells(9, x + 1) = "VALUE"
    
    oSheet.Cells(10, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(10, x + 1) = "=sum(" & mStringSumAmt & ")"
    mStringSum = ""
    mStringSumAmt = ""
    
    For R = 2 To x - 1
        If oSheet.Cells(8, R).Value <> "" Then
            mLetter = Split(Cells(10, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(11)
            mLetter = Split(Cells(10, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(11)
        End If
    Next
    oSheet.Cells(11, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(11, x + 1) = "=sum(" & mStringSumAmt & ")"
   mStringSum = ""
    mStringSumAmt = ""
    
   For R = 2 To x - 1
        If oSheet.Cells(8, R).Value <> "" Then
            mLetter = Split(Cells(10, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(12)
            mLetter = Split(Cells(10, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(12)
        End If
    Next
    oSheet.Cells(12, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(12, x + 1) = "=sum(" & mStringSumAmt & ")"
    mStringSum = ""
    mStringSumAmt = ""
    
    For R = 2 To x - 1
        If oSheet.Cells(8, R).Value <> "" Then
            mLetter = Split(Cells(10, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(13)
            mLetter = Split(Cells(10, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(13)
        End If
    Next
    oSheet.Cells(13, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(13, x + 1) = "=sum(" & mStringSumAmt & ")"
    
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(8, R).Value <> "" Then
            mLetter = Split(Cells(10, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(13)
            mLetter = Split(Cells(10, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(13)
        End If
    Next
    oSheet.Cells(14, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(14, x + 1) = "=sum(" & mStringSumAmt & ")"
   
    oSheet.Range(oSheet.Cells(8, x), oSheet.Cells(8, x + 1)).Merge (True)
    oSheet.Cells(8, x).HorizontalAlignment = xlCenter
    oSheet.Cells(8, x).VerticalAlignment = xlCenter
    Dim ri As Integer
    For ri = 8 To 15
        oSheet.Cells(ri, x + 1).Borders(xlOutline).LineStyle = xlContinuous
        oSheet.Cells(ri, x + 1).Borders(xlBottom).LineStyle = xlContinuous
        oSheet.Cells(ri, x + 1).Borders(xlRight).LineStyle = xlContinuous
        oSheet.Cells(ri, x + 1).Borders(xlTop).LineStyle = xlContinuous
        oSheet.Cells(ri, x).Borders(xlOutline).LineStyle = xlContinuous
        oSheet.Cells(ri, x).Borders(xlBottom).LineStyle = xlContinuous
        oSheet.Cells(ri, x).Borders(xlRight).LineStyle = xlContinuous
        oSheet.Cells(ri, x).Borders(xlTop).LineStyle = xlContinuous
    Next
    getbelow42
    getbelow32
    getbelow13
    
    Dim ColumnLetter As String
    For y = 2 To abc
        ColumnLetter = Split(Cells(1, y).Address, "$")(1)
        oSheet.Cells(50, 1) = "TOTAL"
        oSheet.Cells(50, y) = "=+" & ColumnLetter & "44+" & ColumnLetter & "33+" & ColumnLetter & "22"
    Next
    For ri = 1 To abc
        oSheet.Cells(50, ri).Borders(xlOutline).LineStyle = xlContinuous
        oSheet.Cells(50, ri).Borders(xlBottom).LineStyle = xlContinuous
        oSheet.Cells(50, ri).Borders(xlRight).LineStyle = xlContinuous
        oSheet.Cells(50, ri).Borders(xlTop).LineStyle = xlContinuous
        
    Next
    oSheet.Range(oSheet.Cells(8, 12), oSheet.Cells(8, 13)).Merge (True)
    oSheet.Cells(mFixrow, x).HorizontalAlignment = xlCenter
    oSheet.Cells(mFixrow, x).VerticalAlignment = xlCenter
    oSheet.Columns.AutoFit
    Unload Me
    'oBook.Close
End Function
Private Function getbelow42()
    Dim mstr As String, mrow As Integer
    mrow = 18
    
    oSheet.Cells(18, 1) = "                      BELOW 42                                        "
    oSheet.Range("A18:K18").Merge (True)
    'oSheet.Cells(mrow, 1).ColumnWidth = 20.22
    oSheet.Cells.Font.Size = 14
    'oSheet.Cells.Font.Bold = True
'    Dim mstr As String
'    mstr = "Select YearCode+Type+Prefix+Sno+Srl as Link,xGrade,xod as OD,Round(Cast(Sum(Qty) as Money),3) as Qty,Cast(Sum(Qty*Rate) as Money) as Amt,Rate," _
'            & " Round(Cast(Sum(Pending) as Money),3)  as Pending into TmpReportOA From ORdersstk where Branch='HO' and SUbtype='OS' And Docdate>'01-Apr-2010' And Docdate<= '" + Format(meddate, "DD-MMM-YYYY") + "' and CloseFlag=0 and Cancflag=0 and xGrade<>'' " _
'            & " and type in('OEP','WES','SET','SPP','SEB') Group By Rate,xGrade,xod,Yearcode+Type+Prefix+Sno+Srl "
'
'    cnnData.Execute mstr
'
   ' mstr = "Update TmpReportOA Set Pending=Qty-Isnull((Select isnull(Sum(Abs(Qty)),0) from Stock S Where Branch='HO' and Subtype='OC' and ordNumber=TmpReportOA.Link),0)"
   ' cnnData.Execute mstr
    
    mstr = "Select xGrade,Round(Sum(Qty),3) as Qty,Round(Sum(Amt),2) as Amt,Round(Sum(Case When Pending<0 then 0 Else Pending End),3) as Pending," _
            & " Round(Sum(Case When Pending<0 then 0 Else Pending End*Rate),2) as PendingAmt From TmpReportOA Where Cast(Case When charindex('*',od)<>0 then Left(od,charindex('*',od)-1) else Replace(OD,'','') end as Money)<=40.00 and Cast(Case When charindex('*',od)<>0 then Left(od,charindex('*',od)-1) else Replace(OD,'','') end as Money)>=33.00 " _
            & " Group By xGrade Having Sum(Case When Pending<0 then 0 Else Pending End)>0.02 order by 1"
    mrow = 18 + 2
    Dim mAbc As New ADODB.Recordset
    'oSheet.Cells(mrow, 1) = ""
    'oSheet.Cells(mrow, 2) = ""
    Dim x As Integer, mFixrow As Integer, mFixRow2 As Integer, mFixRowA As String
    x = 2
    mFixrow = mrow
    mFixRow2 = mrow + 1
    mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
    If mAbc.EOF <> True Then
           Do While mAbc.EOF <> True
                oSheet.Cells(mFixrow, x) = mAbc.Fields(0)
                oSheet.Range(oSheet.Cells(mFixrow, x), oSheet.Cells(mFixrow, x + 1)).Merge (True)
                oSheet.Cells(mFixrow, x).HorizontalAlignment = xlCenter
                oSheet.Cells(mFixrow, x).VerticalAlignment = xlCenter
                
                oSheet.Cells(mFixRow2 + 1, 1) = "PENDING OA"
                oSheet.Cells(mFixRow2 + 1, 1).ColumnWidth = 26.86
                oSheet.Cells(mFixRow2 + 1, 1).Font.Bold = False
                
                oSheet.Cells(mFixRow2, x) = "QTY"
                oSheet.Cells(mFixRow2, x).Font.Bold = False
                
                oSheet.Cells(mFixRow2, x + 1) = "VALUE"
                oSheet.Cells(mFixRow2, x + 1).Font.Bold = False
                
                oSheet.Cells(mFixRow2 + 1, x) = mAbc!pending
                oSheet.Cells(mFixRow2 + 1, x).Font.Bold = False
                
                oSheet.Cells(mFixRow2 + 1, x + 1) = mAbc!PendingAmt
                oSheet.Cells(mFixRow2 + 1, x + 1).Font.Bold = False
                
                x = x + 2
                mAbc.MoveNext
           Loop
    End If
    mAbc.Close
         Dim mletterabc As String
    mletterabc = Split(Cells(22, x).Address, "$")(1)
            oSheet.Range("B22:" & mletterabc & "22").Select
            With Selection
                .NumberFormat = "############0"
            End With
       
    Dim z As Integer, y As Integer, mGrade As String, mTotalGrade As String
    Dim mV As String
    z = x
    Dim a As Integer
    For a = 2 To x - 1
        oSheet.Cells(23, 1) = "ELIGIBLE IMPORT"

        oSheet.Cells(23, 1).ColumnWidth = 26.86
        oSheet.Cells(23, 1).Font.Bold = False
         mV = oSheet.Cells(20, a).Value
        If Val(Round(Val(oSheet.Cells(22, a).Value))) <> 0 And mV <> "" Then
            oSheet.Cells(23, a) = Round(Val(oSheet.Cells(22, a).Value) * 118 / 100)
            oSheet.Cells(23, a).Font.Bold = False
            oSheet.Cells(23, a + 1) = Round(Val(oSheet.Cells(22, a + 1).Value) * 86.95 / 100)
            oSheet.Cells(23, a + 1).Font.Bold = False
        End If
    
    Next
    
    
'    mstr = "Select CRate,Srl,Convert(varchar(10),Docdate,103) as Docdate, f040 as F040,Convert(Varchar(10),DeliveryDate,103) as Link, " _
'          & "   SUM(Qty) as OQty,SUM(Qty2) as OQty2,SUM(pending) as OPending,OAQty,SUM(recQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(Amt) as PendingAmount,xOd,xthk,xSpec,xNoi,xLength,xWfi,xGrade into TmpReportpo1  from TMpReportPO " _
'          & " Group By Srl,f040,OAQty,DeliveryDate,Docdate,xOd,xthk,xSpec,xNoi,xLength,xWfi,xGrade,Crate having (sum(Pending)>0 or   sum(trQty)>0)"
'    cnnData.Execute mstr
'
    
    For y = 2 To x - 1
        mGrade = oSheet.Cells(20, y).Value
        mTotalGrade = mTotalGrade + ",'" + mGrade + "'"
        If mGrade <> "" Then
        'changess made by ritesh as per requirement OD 42>mm
            mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>=42.00 and Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>32.00 and xGrade='" + mGrade + "' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        
            mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
            
            If mAbc.EOF <> True Then
                Do While mAbc.EOF <> True
                        oSheet.Cells(24, 1) = "PENDING PO"
                        oSheet.Cells(24, 1).ColumnWidth = 26.86
                        oSheet.Cells(24, 1).Font.Bold = False
                        If Val(mAbc!opending) > 0 Then
                            oSheet.Cells(24, y) = mAbc!opending
                            oSheet.Cells(24, y).Font.Bold = False
                            oSheet.Cells(24, y + 1) = mAbc!PendingAmount
                            oSheet.Cells(24, y + 1).Font.Bold = False
                        End If
                        'y = y + 2
                    mAbc.MoveNext
                Loop
            Else
                 'y = y + 2
            End If
            mAbc.Close
        End If
    Next
    
    mTotalGrade = Mid(mTotalGrade, 2, Len(mTotalGrade))
    
        'mstr = " Select xGrade,SUM(Qty) as OQty,SUM(Qty2) as OQty2,SUM(pending) as OPending,SUM(recQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(Amt) as PendingAmount   from TmpReportPO " _
        '& " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>42.00 and xGrade not in (" + mTotalGrade + ") and xgrade<>'' Group By xGrade having (sum(Pending)>0 or   sum(trQty)>0) order by xgrade"
    mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)<=42.00 and Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>32.00 and xGrade not in (" + mTotalGrade + ") and xgrade<>'' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
        
        If mAbc.EOF <> True Then
            Do While mAbc.EOF <> True
                    oSheet.Cells(20, x) = mAbc.Fields(0)
                    oSheet.Cells(20, x).ColumnWidth = 26.86
                    'oSheet.Cells(20, x).Font.Bold = True
                    oSheet.Cells(21, x) = "QTY"
                    oSheet.Cells(21, x).ColumnWidth = 26.86
                    oSheet.Cells(21, x).Font.Bold = False
                    oSheet.Cells(21, x + 1) = "VALUE"
                    oSheet.Cells(21, x + 1).ColumnWidth = 26.86
                    oSheet.Cells(21, x + 1).Font.Bold = False
                    
                    If Val(mAbc!opending) > 0 Then
                        oSheet.Cells(24, x) = mAbc!opending
                        oSheet.Cells(24, x).Font.Bold = False
                        oSheet.Cells(24, x + 1) = mAbc!PendingAmount
                        oSheet.Cells(24, x + 1).Font.Bold = False
                    End If
                    x = x + 2
                mAbc.MoveNext
            Loop
        Else
             x = x + 2
        End If
        mAbc.Close
    'Dim mletterabc As String
    mletterabc = Split(Cells(24, x).Address, "$")(1)
            oSheet.Range("B24:" & mletterabc & "24").Select
            With Selection
                .NumberFormat = "############0"
            End With
    
'.new added     15102022
For y = 2 To x - 1
        mGrade = oSheet.Cells(20, y).Value
        mTotalGrade = mTotalGrade + ",'" + mGrade + "'"
        If mGrade <> "" Then
            mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)<=40.00 and Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>=33.00  and xGrade='" + mGrade + "' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        
            mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
            
            If mAbc.EOF <> True Then
                Do While mAbc.EOF <> True
                        oSheet.Cells(25, 1) = "PENDING PO IN TRANSIT"
                        oSheet.Cells(25, 1).ColumnWidth = 26.86
                        oSheet.Cells(25, 1).Font.Bold = False
                        If Val(mAbc!trQty) > 0 Then
                            oSheet.Cells(25, y) = mAbc!trQty
                            oSheet.Cells(25, y).Font.Bold = False
                            oSheet.Cells(25, y + 1) = mAbc!TRAmt
                            oSheet.Cells(25, y + 1).Font.Bold = False
                        End If
                                oSheet.Cells(25, 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(25, 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(25, 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(25, 1).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(25, y).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(25, y).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(25, y).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(25, y).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(25, y + 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(25, y + 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(25, y + 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(25, y + 1).Borders(xlTop).LineStyle = xlContinuous
        
                        
                        'y = y + 2
                    mAbc.MoveNext
                Loop
            Else
                 'y = y + 2
            End If
            mAbc.Close
        End If
    Next
    
    mletterabc = Split(Cells(25, x).Address, "$")(1)
            oSheet.Range("B25:" & mletterabc & "25").Select
            With Selection
                .NumberFormat = "############0"
            End With
    '''
    
    Dim b As Integer
    For b = 2 To x - 1
        oSheet.Cells(26, 1) = "PENDING FOR IMPORT"
        oSheet.Cells(26, 1).ColumnWidth = 26.86
        oSheet.Cells(26, 1).Font.Bold = False
        oSheet.Cells(26, b) = Round(Val(oSheet.Cells(23, b).Value) - Val(oSheet.Cells(24, b).Value) - Val(oSheet.Cells(25, b).Value), 0)
        oSheet.Cells(26, b).Font.Bold = False
        oSheet.Cells(26, b + 1) = Round(Val(oSheet.Cells(23, b).Value) - Val(oSheet.Cells(24, b).Value) - Val(oSheet.Cells(25, b).Value), 0)
        oSheet.Cells(26, b + 1).Font.Bold = False
    Next
    
    'New addded 29072020
    Dim R As Integer, mStringSum As String, mLetter As String, mStringSumAmt As String
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(20, R).Value <> "" Then
            mLetter = Split(Cells(20, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(22)
            mLetter = Split(Cells(20, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(22)
        End If
    Next
    oSheet.Cells(20, x) = "TOTAL"
    oSheet.Cells(21, x) = "QTY"
    oSheet.Cells(21, x + 1) = "VALUE"

    oSheet.Cells(22, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(22, x + 1) = "=sum(" & mStringSumAmt & ")"
    mStringSum = ""
    mStringSumAmt = ""

    For R = 2 To x - 1
        If oSheet.Cells(20, R).Value <> "" Then
            mLetter = Split(Cells(20, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(23)
            mLetter = Split(Cells(20, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(23)
        End If
    Next
    oSheet.Cells(23, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(23, x + 1) = "=sum(" & mStringSumAmt & ")"

    mStringSum = ""
    mStringSumAmt = ""

    For R = 2 To x - 1
        If oSheet.Cells(20, R).Value <> "" Then
            mLetter = Split(Cells(20, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(24)
            mLetter = Split(Cells(20, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(24)
        End If
    Next
    oSheet.Cells(24, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(24, x + 1) = "=sum(" & mStringSumAmt & ")"

        mStringSum = ""
    mStringSumAmt = ""


    For R = 2 To x - 1
        If oSheet.Cells(20, R).Value <> "" Then
            mLetter = Split(Cells(20, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(25)
            mLetter = Split(Cells(20, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(25)
        End If
    Next
    oSheet.Cells(25, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(25, x + 1) = "=sum(" & mStringSumAmt & ")"
    oSheet.Cells(25, x).Font.Bold = True
        mStringSum = ""
    mStringSumAmt = ""

    For R = 2 To x - 1
        If oSheet.Cells(20, R).Value <> "" Then
            mLetter = Split(Cells(20, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(25)
            mLetter = Split(Cells(20, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(25)
        End If
    Next
    oSheet.Cells(26, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(26, x + 1) = "=sum(" & mStringSumAmt & ")"
    oSheet.Cells(26, x).Font.Bold = True
    
    oSheet.Range(oSheet.Cells(20, x), oSheet.Cells(20, x + 1)).Merge (True)
    oSheet.Cells(20, x).HorizontalAlignment = xlCenter
    oSheet.Cells(20, x).VerticalAlignment = xlCenter
    Dim ri As Integer, rit As Integer
    For ri = 20 To 25
        For rit = 1 To x
            oSheet.Cells(ri, rit + 1).Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlRight).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlRight).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlTop).LineStyle = xlContinuous
        Next
    Next
    
    
    
End Function
Private Function getbelow32()
    Dim mstr As String, mrow As Integer
    mrow = 29
    
    oSheet.Cells(29, 1) = "                      BELOW 32                                        "
    oSheet.Range("A29:K29").Merge (True)
    'oSheet.Cells(mrow, 1).ColumnWidth = 20.22
    oSheet.Cells.Font.Size = 14
    'oSheet.Cells.Font.Bold = True
'    Dim mstr As String
'    mstr = "Select YearCode+Type+Prefix+Sno+Srl as Link,xGrade,xod as OD,Round(Cast(Sum(Qty) as Money),3) as Qty,Cast(Sum(Qty*Rate) as Money) as Amt,Rate," _
'            & " Round(Cast(Sum(Pending) as Money),3)  as Pending into TmpReportOA From ORdersstk where Branch='HO' and SUbtype='OS' And Docdate>'01-Apr-2010' And Docdate<= '" + Format(meddate, "DD-MMM-YYYY") + "' and CloseFlag=0 and Cancflag=0 and xGrade<>'' " _
'            & " and type in('OEP','WES','SET','SPP','SEB') Group By Rate,xGrade,xod,Yearcode+Type+Prefix+Sno+Srl "
'
'    cnnData.Execute mstr
'
   ' mstr = "Update TmpReportOA Set Pending=Qty-Isnull((Select isnull(Sum(Abs(Qty)),0) from Stock S Where Branch='HO' and Subtype='OC' and ordNumber=TmpReportOA.Link),0)"
   ' cnnData.Execute mstr
    
    mstr = "Select xGrade,Round(Sum(Qty),3) as Qty,Round(Sum(Amt),2) as Amt,Round(Sum(Case When Pending<0 then 0 Else Pending End),3) as Pending," _
            & " Round(Sum(Case When Pending<0 then 0 Else Pending End*Rate),2) as PendingAmt From TmpReportOA Where Cast(Case When charindex('*',od)<>0 then Left(od,charindex('*',od)-1) else Replace(OD,'','') end as Money)<=32.00 and Cast(Case When charindex('*',od)<>0 then Left(od,charindex('*',od)-1) else Replace(OD,'','') end as Money)>13.00 " _
            & " Group By xGrade Having Sum(Case When Pending<0 then 0 Else Pending End)>0.02 order by 1"
    mrow = 29 + 2
    Dim mAbc As New ADODB.Recordset
    'oSheet.Cells(mrow, 1) = ""
    'oSheet.Cells(mrow, 2) = ""
    Dim x As Integer, mFixrow As Integer, mFixRow2 As Integer, mFixRowA As String
    x = 2
    mFixrow = mrow
    mFixRow2 = mrow + 1
    mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
    If mAbc.EOF <> True Then
           Do While mAbc.EOF <> True
                oSheet.Cells(mFixrow, x) = mAbc.Fields(0)
                oSheet.Range(oSheet.Cells(mFixrow, x), oSheet.Cells(mFixrow, x + 1)).Merge (True)
                oSheet.Cells(mFixrow, x).HorizontalAlignment = xlCenter
                oSheet.Cells(mFixrow, x).VerticalAlignment = xlCenter
                
                oSheet.Cells(mFixRow2 + 1, 1) = "PENDING OA"
                oSheet.Cells(mFixRow2 + 1, 1).ColumnWidth = 26.86
                oSheet.Cells(mFixRow2 + 1, 1).Font.Bold = False
                
                oSheet.Cells(mFixRow2, x) = "QTY"
                oSheet.Cells(mFixRow2, x).Font.Bold = False
                
                oSheet.Cells(mFixRow2, x + 1) = "VALUE"
                oSheet.Cells(mFixRow2, x + 1).Font.Bold = False
                
                oSheet.Cells(mFixRow2 + 1, x) = mAbc!pending
                oSheet.Cells(mFixRow2 + 1, x).Font.Bold = False
                
                oSheet.Cells(mFixRow2 + 1, x + 1) = mAbc!PendingAmt
                oSheet.Cells(mFixRow2 + 1, x + 1).Font.Bold = False
                
                x = x + 2
                mAbc.MoveNext
           Loop
    End If
    mAbc.Close
           
     Dim mletterabc As String
    mletterabc = Split(Cells(33, x).Address, "$")(1)
            oSheet.Range("B33:" & mletterabc & "33").Select
            With Selection
                .NumberFormat = "############0"
            End With
            
    Dim z As Integer, y As Integer, mGrade As String, mTotalGrade As String
    Dim mV As String
    z = x
    Dim a As Integer
    For a = 2 To x - 1
        oSheet.Cells(34, 1) = "ELIGIBLE IMPORT"

        oSheet.Cells(34, 1).ColumnWidth = 26.86
        oSheet.Cells(34, 1).Font.Bold = False
        mV = oSheet.Cells(31, a).Value
        If Val(Round(Val(oSheet.Cells(33, a).Value))) <> 0 And mV <> "" Then
            oSheet.Cells(34, a) = Round(Val(oSheet.Cells(33, a).Value) * 118 / 100)
            oSheet.Cells(34, a).Font.Bold = False
            oSheet.Cells(34, a + 1) = Round(Val(oSheet.Cells(33, a + 1).Value) * 86.95 / 100)
            oSheet.Cells(34, a + 1).Font.Bold = False
        End If
    
    Next
    
    
'    mstr = "Select CRate,Srl,Convert(varchar(10),Docdate,103) as Docdate, f040 as F040,Convert(Varchar(10),DeliveryDate,103) as Link, " _
'          & "   SUM(Qty) as OQty,SUM(Qty2) as OQty2,SUM(pending) as OPending,OAQty,SUM(recQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(Amt) as PendingAmount,xOd,xthk,xSpec,xNoi,xLength,xWfi,xGrade into TmpReportpo1  from TMpReportPO " _
'          & " Group By Srl,f040,OAQty,DeliveryDate,Docdate,xOd,xthk,xSpec,xNoi,xLength,xWfi,xGrade,Crate having (sum(Pending)>0 or   sum(trQty)>0)"
'    cnnData.Execute mstr
'
    
    For y = 2 To x - 1
        mGrade = oSheet.Cells(31, y).Value
        mTotalGrade = mTotalGrade + ",'" + mGrade + "'"
        If mGrade <> "" Then
            mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)<42.00 and Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>=33.40 and xGrade='" + mGrade + "' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        
            mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
            
            If mAbc.EOF <> True Then
                Do While mAbc.EOF <> True
                        oSheet.Cells(35, 1) = "PENDING PO"
                        oSheet.Cells(35, 1).ColumnWidth = 26.86
                        oSheet.Cells(35, 1).Font.Bold = False
                        If Val(mAbc!opending) > 0 Then
                            oSheet.Cells(35, y) = mAbc!opending
                            oSheet.Cells(35, y).Font.Bold = False
                            oSheet.Cells(35, y + 1) = mAbc!PendingAmount
                            oSheet.Cells(35, y + 1).Font.Bold = False
                        End If
                        'y = y + 2
                    mAbc.MoveNext
                Loop
            Else
                 'y = y + 2
            End If
            mAbc.Close
        End If
    Next
    'Dim mletterabc As String
    mletterabc = Split(Cells(35, x).Address, "$")(1)
            oSheet.Range("b35:" & mletterabc & "35").Select
            With Selection
                .NumberFormat = "############0"
            End With
    mTotalGrade = Mid(mTotalGrade, 2, Len(mTotalGrade))
    
        'mstr = " Select xGrade,SUM(Qty) as OQty,SUM(Qty2) as OQty2,SUM(pending) as OPending,SUM(recQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(Amt) as PendingAmount   from TmpReportPO " _
        '& " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>42.00 and xGrade not in (" + mTotalGrade + ") and xgrade<>'' Group By xGrade having (sum(Pending)>0 or   sum(trQty)>0) order by xgrade"
    mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)<=32.00 and Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>13.00 and xGrade not in (" + mTotalGrade + ") and xgrade<>'' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
        
        If mAbc.EOF <> True Then
            Do While mAbc.EOF <> True
                    oSheet.Cells(31, x) = mAbc.Fields(0)
                    oSheet.Cells(31, x).ColumnWidth = 26.86
                    'oSheet.Cells(31, x).Font.Bold = True
                    oSheet.Cells(32, x) = "QTY"
                    oSheet.Cells(32, x).ColumnWidth = 26.86
                    oSheet.Cells(32, x).Font.Bold = False
                    oSheet.Cells(32, x + 1) = "VALUE"
                    oSheet.Cells(32, x + 1).ColumnWidth = 26.86
                    oSheet.Cells(32, x + 1).Font.Bold = False
                    
                    If Val(mAbc!opending) > 0 Then
                        oSheet.Cells(35, x) = mAbc!opending
                        oSheet.Cells(35, x).Font.Bold = False
                        oSheet.Cells(35, x + 1) = mAbc!PendingAmount
                        oSheet.Cells(35, x + 1).Font.Bold = False
                    End If
                    x = x + 2
                mAbc.MoveNext
            Loop
        Else
             x = x + 2
        End If
        mAbc.Close
    
    
    
'.new added     15102022
For y = 2 To x - 1
        mGrade = oSheet.Cells(31, y).Value
        mTotalGrade = mTotalGrade + ",'" + mGrade + "'"
        If mGrade <> "" Then
            mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where  Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xod,'','') end as Money)<=32.00 and Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xod,'','') end as Money)>13.00  and xGrade='" + mGrade + "' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        
            mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
            
            If mAbc.EOF <> True Then
                Do While mAbc.EOF <> True
                        oSheet.Cells(36, 1) = "PENDING PO IN TRANSIT"
                        oSheet.Cells(36, 1).ColumnWidth = 26.86
                        oSheet.Cells(36, 1).Font.Bold = False
                        If Val(mAbc!trQty) > 0 Then
                            oSheet.Cells(36, y) = mAbc!trQty
                            oSheet.Cells(36, y).Font.Bold = False
                            oSheet.Cells(36, y + 1) = mAbc!TRAmt
                            oSheet.Cells(36, y + 1).Font.Bold = False
                        End If
                                oSheet.Cells(36, 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(36, 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(36, 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(36, 1).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(36, y).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(36, y).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(36, y).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(36, y).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(36, y + 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(36, y + 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(36, y + 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(36, y + 1).Borders(xlTop).LineStyle = xlContinuous
        
                        
                        'y = y + 2
                    mAbc.MoveNext
                Loop
            Else
                 'y = y + 2
            End If
            mAbc.Close
        End If
    Next
    
    mletterabc = Split(Cells(36, x).Address, "$")(1)
            oSheet.Range("B36:" & mletterabc & "36").Select
            With Selection
                .NumberFormat = "############0"
            End With
    '''
    
    
    Dim b As Integer
    For b = 2 To x - 1
        oSheet.Cells(37, 1) = "PENDING FOR IMPORT"
        oSheet.Cells(37, 1).ColumnWidth = 26.86
        oSheet.Cells(37, 1).Font.Bold = False
        oSheet.Cells(37, b) = Round(Val(oSheet.Cells(34, b).Value) - Val(oSheet.Cells(35, b).Value) - Val(oSheet.Cells(36, b).Value), 0)
        oSheet.Cells(37, b).Font.Bold = False
        oSheet.Cells(37, b + 1) = Round(Val(oSheet.Cells(34, b).Value) - Val(oSheet.Cells(35, b).Value) - Val(oSheet.Cells(36, b).Value), 0)
        oSheet.Cells(37, b + 1).Font.Bold = False
    Next
    
    'New addded 29072020
    Dim R As Integer, mStringSum As String, mLetter As String, mStringSumAmt As String
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(31, R).Value <> "" Then
            mLetter = Split(Cells(31, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(33)
            mLetter = Split(Cells(31, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(33)
        End If
    Next
    
    oSheet.Cells(31, x) = "TOTAL"
    oSheet.Cells(32, x) = "QTY"
    oSheet.Cells(32, x + 1) = "VALUE"
    oSheet.Cells(33, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(33, x + 1) = "=sum(" & mStringSumAmt & ")"
    
    mStringSum = ""
    mStringSumAmt = ""

    For R = 2 To x - 1
        If oSheet.Cells(31, R).Value <> "" Then
            mLetter = Split(Cells(31, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(34)
            mLetter = Split(Cells(31, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(34)
        End If
    Next
    oSheet.Cells(34, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(34, x + 1) = "=sum(" & mStringSumAmt & ")"

    mStringSum = ""
    mStringSumAmt = ""

    For R = 2 To x - 1
        If oSheet.Cells(31, R).Value <> "" Then
            mLetter = Split(Cells(31, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(35)
            mLetter = Split(Cells(20, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(35)
        End If
    Next
    oSheet.Cells(35, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(35, x + 1) = "=sum(" & mStringSumAmt & ")"

    mStringSum = ""
    mStringSumAmt = ""

    For R = 2 To x - 1
        If oSheet.Cells(31, R).Value <> "" Then
            mLetter = Split(Cells(31, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(36)
            mLetter = Split(Cells(31, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(36)
        End If
    Next
    
    oSheet.Cells(36, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(36, x + 1) = "=sum(" & mStringSumAmt & ")"
    
    mStringSum = ""
    mStringSumAmt = ""

    For R = 2 To x - 1
        If oSheet.Cells(31, R).Value <> "" Then
            mLetter = Split(Cells(31, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(36)
            mLetter = Split(Cells(31, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(36)
        End If
    Next
    
    oSheet.Cells(37, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(37, x + 1) = "=sum(" & mStringSumAmt & ")"
    oSheet.Cells(37, x).Font.Bold = True
    oSheet.Range(oSheet.Cells(20, x), oSheet.Cells(31, x + 1)).Merge (True)
    oSheet.Cells(31, x).HorizontalAlignment = xlCenter
    oSheet.Cells(31, x).VerticalAlignment = xlCenter
    Dim ri As Integer, rit As Integer
    
    For ri = 31 To 37
        For rit = 1 To x
            oSheet.Cells(ri, rit + 1).Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlRight).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlRight).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlTop).LineStyle = xlContinuous
        Next
    Next
End Function


Private Function getbelow13()
    Dim mstr As String, mrow As Integer
    mrow = 40
    
    oSheet.Cells(40, 1) = "                      BELOW 13                                        "
    oSheet.Range("A40:K40").Merge (True)
    'oSheet.Cells(mrow, 1).ColumnWidth = 20.22
    oSheet.Cells.Font.Size = 14
    oSheet.Cells(40, 1).Font.Bold = True
'    Dim mstr As String
'    mstr = "Select YearCode+Type+Prefix+Sno+Srl as Link,xGrade,xod as OD,Round(Cast(Sum(Qty) as Money),3) as Qty,Cast(Sum(Qty*Rate) as Money) as Amt,Rate," _
'            & " Round(Cast(Sum(Pending) as Money),3)  as Pending into TmpReportOA From ORdersstk where Branch='HO' and SUbtype='OS' And Docdate>'01-Apr-2010' And Docdate<= '" + Format(meddate, "DD-MMM-YYYY") + "' and CloseFlag=0 and Cancflag=0 and xGrade<>'' " _
'            & " and type in('OEP','WES','SET','SPP','SEB') Group By Rate,xGrade,xod,Yearcode+Type+Prefix+Sno+Srl "
'
'    cnnData.Execute mstr
'
   ' mstr = "Update TmpReportOA Set Pending=Qty-Isnull((Select isnull(Sum(Abs(Qty)),0) from Stock S Where Branch='HO' and Subtype='OC' and ordNumber=TmpReportOA.Link),0)"
   ' cnnData.Execute mstr
    
    mstr = "Select xGrade,Round(Sum(Qty),3) as Qty,Round(Sum(Amt),2) as Amt,Round(Sum(Case When Pending<0 then 0 Else Pending End),3) as Pending," _
            & " Round(Sum(Case When Pending<0 then 0 Else Pending End*Rate),2) as PendingAmt From TmpReportOA Where Cast(Case When charindex('*',od)<>0 then Left(od,charindex('*',od)-1) else Replace(OD,'','') end as Money)<=13.00 " _
            & " Group By xGrade Having Sum(Case When Pending<0 then 0 Else Pending End)>0.02 order by 1"
    mrow = 40 + 2
    Dim mAbc As New ADODB.Recordset
    'oSheet.Cells(mrow, 1) = ""
    'oSheet.Cells(mrow, 2) = ""
    Dim x As Integer, mFixrow As Integer, mFixRow2 As Integer, mFixRowA As String
    x = 2
    mFixrow = mrow
    mFixRow2 = mrow + 1
    mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
    If mAbc.EOF <> True Then
           Do While mAbc.EOF <> True
                oSheet.Cells(mFixrow, x) = mAbc.Fields(0)
                oSheet.Range(oSheet.Cells(mFixrow, x), oSheet.Cells(mFixrow, x + 1)).Merge (True)
                oSheet.Cells(mFixrow, x).HorizontalAlignment = xlCenter
                oSheet.Cells(mFixrow, x).VerticalAlignment = xlCenter
                
                oSheet.Cells(mFixRow2 + 1, 1) = "PENDING OA"
                oSheet.Cells(mFixRow2 + 1, 1).ColumnWidth = 26.86
                oSheet.Cells(mFixRow2 + 1, 1).Font.Bold = False
                
                oSheet.Cells(mFixRow2, x) = "QTY"
                oSheet.Cells(mFixRow2, x).Font.Bold = False
                
                oSheet.Cells(mFixRow2, x + 1) = "VALUE"
                oSheet.Cells(mFixRow2, x + 1).Font.Bold = False
                
                oSheet.Cells(mFixRow2 + 1, x) = mAbc!pending
                oSheet.Cells(mFixRow2 + 1, x).Font.Bold = False
                
                oSheet.Cells(mFixRow2 + 1, x + 1) = mAbc!PendingAmt
                oSheet.Cells(mFixRow2 + 1, x + 1).Font.Bold = False
                
                x = x + 2
                mAbc.MoveNext
           Loop
    End If
    mAbc.Close
           
     Dim mletterabc As String
    mletterabc = Split(Cells(44, x).Address, "$")(1)
            oSheet.Range("B44:" & mletterabc & "44").Select
            With Selection
                .NumberFormat = "############0"
            End With
    Dim z As Integer, y As Integer, mGrade As String, mTotalGrade As String
    Dim mV As String
    z = x
    Dim a As Integer
    For a = 2 To x - 1
        oSheet.Cells(45, 1) = "ELIGIBLE IMPORT"

        oSheet.Cells(45, 1).ColumnWidth = 26.86
        oSheet.Cells(45, 1).Font.Bold = False
         mV = oSheet.Cells(42, a).Value
        If Val(Round(Val(oSheet.Cells(44, a).Value))) <> 0 And mV <> "" Then
            oSheet.Cells(45, a) = Round(Val(oSheet.Cells(44, a).Value) * 114 / 100)
            oSheet.Cells(45, a).Font.Bold = False
            oSheet.Cells(45, a + 1) = Round(Val(oSheet.Cells(44, a + 1).Value) * 86.95 / 100)
            oSheet.Cells(45, a + 1).Font.Bold = False
        End If
    
    Next
    
    
'    mstr = "Select CRate,Srl,Convert(varchar(10),Docdate,103) as Docdate, f040 as F040,Convert(Varchar(10),DeliveryDate,103) as Link, " _
'          & "   SUM(Qty) as OQty,SUM(Qty2) as OQty2,SUM(pending) as OPending,OAQty,SUM(recQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(Amt) as PendingAmount,xOd,xthk,xSpec,xNoi,xLength,xWfi,xGrade into TmpReportpo1  from TMpReportPO " _
'          & " Group By Srl,f040,OAQty,DeliveryDate,Docdate,xOd,xthk,xSpec,xNoi,xLength,xWfi,xGrade,Crate having (sum(Pending)>0 or   sum(trQty)>0)"
'    cnnData.Execute mstr
'
    
    For y = 2 To x - 1
        mGrade = oSheet.Cells(42, y).Value
        mTotalGrade = mTotalGrade + ",'" + mGrade + "'"
        If mGrade <> "" Then
            mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)<33.40 and xGrade='" + mGrade + "' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        
            mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
            
            If mAbc.EOF <> True Then
                Do While mAbc.EOF <> True
                        oSheet.Cells(46, 1) = "PENDING PO"
                        oSheet.Cells(46, 1).ColumnWidth = 26.86
                        oSheet.Cells(46, 1).Font.Bold = False
                        If Val(mAbc!opending) > 0 Then
                            oSheet.Cells(46, y) = mAbc!opending
                            oSheet.Cells(46, y).Font.Bold = False
                            oSheet.Cells(46, y + 1) = mAbc!PendingAmount
                            oSheet.Cells(46, y + 1).Font.Bold = False
                        End If
                        'y = y + 2
                    mAbc.MoveNext
                Loop
            Else
                 'y = y + 2
            End If
            mAbc.Close
        End If
    Next
    
    
    mTotalGrade = Mid(mTotalGrade, 2, Len(mTotalGrade))
    
        'mstr = " Select xGrade,SUM(Qty) as OQty,SUM(Qty2) as OQty2,SUM(pending) as OPending,SUM(recQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(Amt) as PendingAmount   from TmpReportPO " _
        '& " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)>42.00 and xGrade not in (" + mTotalGrade + ") and xgrade<>'' Group By xGrade having (sum(Pending)>0 or   sum(trQty)>0) order by xgrade"
    mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xOD,'','') end as Money)<=13.00 and xGrade not in (" + mTotalGrade + ") and xgrade<>'' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
        
        If mAbc.EOF <> True Then
            Do While mAbc.EOF <> True
                    oSheet.Cells(42, x) = mAbc.Fields(0)
                    oSheet.Cells(42, x).ColumnWidth = 26.86
                    'oSheet.Cells(42, x).Font.Bold = True
                    oSheet.Cells(43, x) = "QTY"
                    oSheet.Cells(43, x).ColumnWidth = 26.86
                    oSheet.Cells(43, x).Font.Bold = False
                    oSheet.Cells(43, x + 1) = "VALUE"
                    oSheet.Cells(43, x + 1).ColumnWidth = 26.86
                    oSheet.Cells(43, x + 1).Font.Bold = False
                    
                    If Val(mAbc!opending) > 0 Then
                        oSheet.Cells(46, x) = mAbc!opending
                        oSheet.Cells(46, x).Font.Bold = False
                        oSheet.Cells(46, x + 1) = mAbc!PendingAmount
                        oSheet.Cells(46, x + 1).Font.Bold = False
                    End If
                    x = x + 2
                mAbc.MoveNext
            Loop
        Else
             x = x + 2
        End If
        mAbc.Close
    
    'Dim mletterabc As String
    mletterabc = Split(Cells(44, x).Address, "$")(1)
            oSheet.Range("B44:" & mletterabc & "44").Select
            With Selection
                .NumberFormat = "############0"
            End With
            
            'Dim mletterabc As String
    mletterabc = Split(Cells(46, x).Address, "$")(1)
            oSheet.Range("B46:" & mletterabc & "46").Select
            With Selection
                .NumberFormat = "############0"
            End With
            
            
'.new added     15102022
For y = 2 To x - 1
        mGrade = oSheet.Cells(42, y).Value
        mTotalGrade = mTotalGrade + ",'" + mGrade + "'"
        If mGrade <> "" Then
            mstr = " Select xGrade,SUM(oQty) as OQty,SUM(oQty2) as OQty2,SUM(Case When opending<0 then 0 Else opending end) as OPending,SUM(GRNQty) as GRNQty,Sum(TrQty) as TrQty,SUM(TRAMT) as TRAmT,SUM(PendingAmount) as PendingAmount   from TmpReportPO1 " _
            & " Where  Cast(Case When charindex('*',xod)<>0 then Left(xod,charindex('*',xod)-1) else Replace(xod,'','') end as Money)<=13.00  and xGrade='" + mGrade + "' Group By xGrade having sum(oPending+isnull(TrQty,0))<>0 order by xgrade"
        
            mAbc.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
            
            If mAbc.EOF <> True Then
                Do While mAbc.EOF <> True
                        oSheet.Cells(47, 1) = "PENDING PO IN TRANSIT"
                        oSheet.Cells(47, 1).ColumnWidth = 26.86
                        oSheet.Cells(47, 1).Font.Bold = False
                        If Val(mAbc!trQty) > 0 Then
                            oSheet.Cells(47, y) = mAbc!trQty
                            oSheet.Cells(47, y).Font.Bold = False
                            oSheet.Cells(47, y + 1) = mAbc!TRAmt
                            oSheet.Cells(47, y + 1).Font.Bold = False
                        End If
                                oSheet.Cells(47, 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(47, 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(47, 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(47, 1).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(47, y).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(47, y).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(47, y).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(47, y).Borders(xlTop).LineStyle = xlContinuous
                                oSheet.Cells(47, y + 1).Borders(xlOutline).LineStyle = xlContinuous
                                oSheet.Cells(47, y + 1).Borders(xlBottom).LineStyle = xlContinuous
                                oSheet.Cells(47, y + 1).Borders(xlRight).LineStyle = xlContinuous
                                oSheet.Cells(47, y + 1).Borders(xlTop).LineStyle = xlContinuous
        
                        
                        'y = y + 2
                    mAbc.MoveNext
                Loop
            Else
                 'y = y + 2
            End If
            mAbc.Close
        End If
    Next
    
    mletterabc = Split(Cells(47, x).Address, "$")(1)
            oSheet.Range("B47:" & mletterabc & "47").Select
            With Selection
                .NumberFormat = "############0"
            End With
    '''
    
            
            
            
    Dim b As Integer
    For b = 2 To x - 1
        oSheet.Cells(48, 1) = "PENDING FOR IMPORT"
        oSheet.Cells(48, 1).ColumnWidth = 26.86
        oSheet.Cells(48, 1).Font.Bold = False
        oSheet.Cells(48, b) = Round(Val(oSheet.Cells(45, b).Value) - Val(oSheet.Cells(46, b).Value) - Val(oSheet.Cells(47, b).Value), 0)
        oSheet.Cells(48, b).Font.Bold = False
        oSheet.Cells(48, b + 1) = Round(Val(oSheet.Cells(45, b).Value) - Val(oSheet.Cells(46, b).Value) - Val(oSheet.Cells(47, b).Value), 0)
        oSheet.Cells(48, b + 1).Font.Bold = False
    Next
    
    
    'New addded 29072020
    Dim R As Integer, mStringSum As String, mLetter As String, mStringSumAmt As String
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(42, R).Value <> "" Then
            mLetter = Split(Cells(42, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(44)
            mLetter = Split(Cells(42, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(44)
        End If
    Next
    
    oSheet.Cells(42, x) = "TOTAL"
    oSheet.Cells(43, x) = "QTY"
    oSheet.Cells(43, x + 1) = "VALUE"
    oSheet.Cells(44, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(44, x + 1) = "=sum(" & mStringSumAmt & ")"
    
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(42, R).Value <> "" Then
            mLetter = Split(Cells(42, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(45)
            mLetter = Split(Cells(42, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(45)
        End If
    Next
    oSheet.Cells(45, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(45, x + 1) = "=sum(" & mStringSumAmt & ")"
    
    
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(42, R).Value <> "" Then
            mLetter = Split(Cells(42, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(46)
            mLetter = Split(Cells(42, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(46)
        End If
    Next
    oSheet.Cells(46, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(46, x + 1) = "=sum(" & mStringSumAmt & ")"
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(42, R).Value <> "" Then
            mLetter = Split(Cells(42, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(47)
            mLetter = Split(Cells(42, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(47)
        End If
    Next
    oSheet.Cells(47, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(47, x + 1) = "=sum(" & mStringSumAmt & ")"
    
    mStringSum = ""
    mStringSumAmt = ""
    For R = 2 To x - 1
        If oSheet.Cells(42, R).Value <> "" Then
            mLetter = Split(Cells(42, R).Address, "$")(1)
            mStringSum = mStringSum + "+" + mLetter + CStr(47)
            mLetter = Split(Cells(42, R + 1).Address, "$")(1)
            mStringSumAmt = mStringSumAmt + "+" + mLetter + CStr(47)
        End If
    Next
    oSheet.Cells(48, x) = "=sum(" & mStringSum & ")"
    oSheet.Cells(48, x + 1) = "=sum(" & mStringSumAmt & ")"
    oSheet.Cells(48, x).Font.Bold = True
    oSheet.Cells(48, x + 1).Font.Bold = True
     
    
    oSheet.Range(oSheet.Cells(42, x), oSheet.Cells(42, x + 1)).Merge (True)
    oSheet.Cells(42, x).HorizontalAlignment = xlCenter
    oSheet.Cells(42, x).VerticalAlignment = xlCenter
    Dim ri As Integer, rit As Integer
    
    For ri = 42 To 48
        For rit = 1 To x
            oSheet.Cells(ri, rit + 1).Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlRight).LineStyle = xlContinuous
            oSheet.Cells(ri, rit + 1).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlRight).LineStyle = xlContinuous
            oSheet.Cells(ri, rit).Borders(xlTop).LineStyle = xlContinuous
    Next
    Next
End Function


Public Function ReadFile(xPath As String) As String
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    'On Error GoTo mfilenotfound
    Open xPath For Input As #1  ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
        MyChar = Input(1, #1)   ' Get one character.
        ReadFile = ReadFile + MyChar
        Debug.Print MyChar
    Loop
    Close #1   ' Close file.
End Function

