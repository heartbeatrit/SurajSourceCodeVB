VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form FrmScriptPnL 
   ClientHeight    =   4905
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   7575
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   Picture         =   "FrmScriptPnL.frx":0000
   ScaleHeight     =   4905
   ScaleWidth      =   7575
   StartUpPosition =   3  'Windows Default
   Begin ComctlLib.ProgressBar ProgressBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   4530
      Visible         =   0   'False
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   661
      _Version        =   327682
      Appearance      =   0
   End
   Begin VB.ComboBox CmbCode 
      Height          =   315
      Left            =   1560
      TabIndex        =   9
      Text            =   "Combo1"
      Top             =   3000
      Width           =   5775
   End
   Begin MSComCtl2.DTPicker FromDate 
      Height          =   375
      Left            =   1560
      TabIndex        =   5
      Top             =   2280
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
      Format          =   196935681
      CurrentDate     =   42427
   End
   Begin ProjetXPButton.XPButton CmdGenerate 
      Height          =   495
      Left            =   5880
      TabIndex        =   4
      Top             =   3720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   873
      Caption         =   "Generate"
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
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1560
      TabIndex        =   2
      Top             =   1680
      Width           =   2175
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1560
      TabIndex        =   1
      Top             =   1200
      Width           =   2175
   End
   Begin MSComCtl2.DTPicker ToDate 
      Height          =   375
      Left            =   3840
      TabIndex        =   6
      Top             =   2280
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
      Format          =   196870145
      CurrentDate     =   42427
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Script Selection"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "To Date"
      Height          =   255
      Left            =   3000
      TabIndex        =   8
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "From Date"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase Name"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Server Name"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Image Image2 
      Height          =   450
      Left            =   1680
      Picture         =   "FrmScriptPnL.frx":AAB5
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   645
      Left            =   240
      Picture         =   "FrmScriptPnL.frx":F06E
      Top             =   120
      Width           =   1500
   End
End
Attribute VB_Name = "FrmScriptPnL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mConn As New ADODB.Connection
Public mRs As New ADODB.Recordset, mRs1 As New ADODB.Recordset
Dim oExcel As Excel.Application
Dim oBook  As Workbook
Dim oSheet As Worksheet
Public Lcount As Integer

Private Sub CmdGenerate_Click()
Dim xGrpCode As String, SqlString
Dim mCount As Integer, mRows As Integer, mCols As Integer
If CmbCode.Text = "" Then
    MsgBox "Script Not selected", vbOKOnly + vbInformation
    Exit Sub
End If

Set oExcel = CreateObject("Excel.Application")

'oExcel.Visible = True
Set oBook = oExcel.Workbooks.Add
   
   
ProgressBar1.Min = (1)
ProgressBar1.Visible = True
ProgressBar1.Value = 1

   'Add data to cells of the first worksheet in the new workbook
Set oSheet = oBook.Worksheets(1)
   mCount = 0
  ' Do While mCount <> LstProdGroup.ListCount
  '     If LstProdGroup.Selected(mCount) = True Then
  '          xGrpCode = "'" + Mid(LstProdGroup.List(mCount), 1, 6) + "'," + xGrpCode
  '     End If
  '     mCount = mCount + 1
  ' Loop
'If xGrpCode <> "" Then xGrpCode = Mid(xGrpCode, 1, Len(xGrpCode) - 1)

'    ToggleCutCopyAndPaste (False)

xGrpCode = "'" + Right(CmbCode.Text, 6) + "'"

If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempStock'") <> "" Then mConn.Execute "DROP TABLE xTempStock"
If FindValue("SELECT name FROM SYSOBJECTS WHERE name='Abc'") <> "" Then mConn.Execute "DROP TABLE Abc"

mConn.Execute "SELECT * INTO xTempStock from Stock WHERE code in (Select Code From Itemmaster Where GRP in (" & xGrpCode & "))  "

SqlString = " select Distinct xTempStock.Code, dateadd(d,-1,'" + Format(FromDate.Value, "DD-MMM-YYYY") + "') as Docdate, isnull((select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0),0)*"
SqlString = SqlString + " isnull((select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc),0)  AS OpeningAmt, "
SqlString = SqlString + " isnull((select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0),0) AS OpeningQty, "
SqlString = SqlString + " 0  AS PurchaseAmt,  0  AS PurchaseQty, 0 AS SalesAmt, 0  AS SalesQty,0  as [Gross Profit Amt], (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)"
SqlString = SqlString + "   AS ClosingQty, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
SqlString = SqlString + "(select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS ClosingAmt  from xTempStock"
SqlString = SqlString + " INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where  "
SqlString = SqlString + " xTempStock.code in (Select Code From Itemmaster Where GRP in (" & xGrpCode & ")) "

SqlString = SqlString + " Union All select xTempStock.Code,xtempstock.Docdate,"
SqlString = SqlString + " 0  AS OpeningAmt,"
SqlString = SqlString + " 0 AS OpeningQty,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * rate, 2) ELSE 0 END)  AS PurchaseAmt,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty , 2) ELSE 0 END)  AS PurchaseQty,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 * rate, 2) ELSE 0 END)  AS SalesAmt,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 , 2) ELSE 0 END)  AS SalesQty,0  as [Gross Profit Amt],"
SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A'  THEN round(qty , 2) ELSE 0 END)  AS ClosingQty,"
SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A'  THEN round(qty * itemrates.fiforate, 2) ELSE 0 END)  AS ClosingAmt"
SqlString = SqlString + "  from xTempStock INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where xTempStock.code in (Select Code From Itemmaster Where GRP in (" & xGrpCode & "))  And Docdate between  '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and '" + Format(ToDate.Value, "DD-MMM-YYYY") + "'  order by 1,2"



mRs.Open SqlString, mConn, adOpenStatic, adLockReadOnly

If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempGroup'") <> "" Then mConn.Execute "DROP TABLE xTempGroup"
If FindValue("SELECT name FROM SYSOBJECTS WHERE name='TmpStk'") <> "" Then
    mConn.Execute "DROP TABLE TmpStk"
    mConn.Execute "Create Table TmpStk (Code varchar(254),Name Varchar(254),OpQty MOney,OpRate MOney,OpAmt Money,PurchQty Money,PurchRate Money,PurchAmt Money,SalesQty Money,SalesRate Money,SalesAmt Money)"
Else
    mConn.Execute "Create Table TmpStk (Code varchar(254),Name Varchar(254),OpQty MOney,OpRate MOney,OpAmt Money,PurchQty Money,PurchRate Money,PurchAmt Money,SalesQty Money,SalesRate Money,SalesAmt Money)"
End If

'SqlString = "Select * into xTempGroup From ( Select Top 1 dateadd(d,-1,'" + Format(FromDate.Value, "DD-MMM-YYYY") + "') as Docdate,  (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
'SqlString = SqlString + " (select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS OpeningAmt, "
'SqlString = SqlString + " (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0) AS OpeningQty, "
'SqlString = SqlString + " 0  AS PurchaseAmt,  0  AS PurchaseQty, 0 AS SalesAmt, 0  AS SalesQty,0  as [Gross Profit Amt], (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)"
'SqlString = SqlString + "   AS ClosingQty, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
'SqlString = SqlString + "(select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS ClosingAmt  from xTempStock"
'SqlString = SqlString + " INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where "
'SqlString = SqlString + " xTempStock.code in (" & xGrpCode & ") "
'
'SqlString = SqlString + "  Union All  select xtempstock.Docdate,"
'SqlString = SqlString + " 0  AS OpeningAmt,"
'SqlString = SqlString + " 0 AS OpeningQty,"
'SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * rate, 2) ELSE 0 END)  AS PurchaseAmt,"
'SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty , 2) ELSE 0 END)  AS PurchaseQty,"
'SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 * rate, 2) ELSE 0 END)  AS SalesAmt,"
'SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 , 2) ELSE 0 END)  AS SalesQty,0 as [Gross Profit Amt],"
'SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' THEN round(abs(qty) , 2) ELSE 0 END)  AS ClosingQty,"
'SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' THEN round(abs(qty) * itemrates.fiforate, 2) ELSE 0 END)  AS ClosingAmt"
'SqlString = SqlString + "  from xTempStock INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where xTempStock.code in (" & xGrpCode & ") And Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And  '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' ) as a    "
'mConn.Execute SqlString
    
    
    Dim mPurchRate As Double, mSalesRate As Double, mOpRate As Double
    
    While mRs.EOF <> True
                If mRs.EOF <> True Then
                        If Val(mRs!OpeningAmt) <> 0 Then
                            mOpRate = IIf(Val(mRs!OpeningAmt) <> 0, Round(Val(mRs!OpeningAmt) / Val(mRs!OpeningQty), 2), 0)
                        Else
                            mOpRate = 0
                        End If
                        If Val(mRs!PurchaseAmt) <> 0 Then
                            mPurchRate = IIf(Val(mRs!PurchaseAmt) <> 0, Round(Val(mRs!PurchaseAmt) / Val(mRs!PurchaseQty), 2), 0)
                        Else
                            mPurchRate = 0
                        End If
                        If Val(mRs!salesAmt) <> 0 Then
                            mSalesRate = IIf(Val(mRs!salesAmt) <> 0, Round(Val(mRs!salesAmt) / Val(mRs!SalesQty), 2), 0)
                        Else
                            mSalesRate = 0
                        End If
                        Dim mName As String
                        mName = FindValue("Select Name From Itemmaster Where code = '" + mRs!COde + "'")
                        
                        SqlString = "Insert Into TmpStk values ('" + mRs!COde + "','" + mName + "'," & Val(mRs!OpeningQty) & "," & Val(mOpRate) & "," & Val(mRs!OpeningAmt) & "," & Val(mRs!PurchaseQty) & "," & mPurchRate & "," & Val(mRs!PurchaseAmt) & "," & Val(mRs!SalesQty) & "," & mSalesRate & "," & Val(mRs!salesAmt) & " )"
                        mConn.Execute SqlString
                       mRs.MoveNext
                End If
    Wend
mRs.Close


mConn.Execute "Delete From TmpStk Where Code in (Select Code From TmpStk T Where (OpQty+PurchQty)-SalesQty=0) "

SqlString = "select Code,Name,SUM(OPQty) as OpQty,Case When Sum(OPAmt) <>0 then SUM(OPAmt)/SUM(OPQty) else 0 ENd as OpRate," _
            & " SUM(OPAmt) as OpAmt,SUM(PurchQty) as PurchQty,Case When Sum(PurchAmt) <>0 then SUM(PurchAmt)/SUM(PurchQty) else 0 ENd as PurchRate,SUM(PurchAmt) as PurchAmt" _
            & " ,SUM(salesQty) as SalesQty,Case When Sum(SalesAmt) <>0 then SUM(SalesAmt)/SUM(SalesQty) else 0 ENd as SalesRate,SUM(SalesAmt) as SalesAmt From TmpStk" _
            & " Group By Code,Name  Having (Sum(OpQty)+Sum(PurchQty)) - Sum(SalesQty) >0 And  Sum(SalesAmt)-Sum(PurchAmt)>0 Order by Code"

mRs.Open SqlString, mConn, adOpenDynamic, adLockReadOnly
    
   mRows = 2
   If UCase(TxtDataBase.Text) = "TFATDEMO" Then
        oSheet.Rows.Cells(2, 1).Formula = "SURAJ ENTERPRSE PVT. LTD."
   ElseIf UCase(TxtDataBase.Text) = "TFATSIPL001" Then
        oSheet.Rows.Cells(2, 1).Formula = "SURAJ IMPEX PVT LTD"
   ElseIf UCase(TxtDataBase.Text) = "TFATDSPL001" Then
        oSheet.Rows.Cells(2, 1).Formula = "DINESH STAINLESS PVT LTD"
   ElseIf UCase(TxtDataBase.Text) = "TFATNMJ001" Then
        oSheet.Rows.Cells(2, 1).Formula = "NISHA MAHESH JAIN"
   End If
    oSheet.Rows.Cells(2, 1).Font.Size = 11
    oSheet.Rows.Cells(2, 1).Font.Bold = True
    
    
    oSheet.Rows.Cells(3, 1).Formula = "From Date : " + Format(FromDate.Value, "DD/MM/YYYY") + " To Date : " + Format(ToDate.Value, "DD/MM/YYYY")
    oSheet.Rows.Cells(3, 1).Font.Size = 11
    oSheet.Rows.Cells(3, 1).Font.Bold = True
    
    oSheet.Rows.Cells(4, 1).Formula = "Script wise Purchase\Sales"
    
    oSheet.Rows.Cells(4, 1).Font.Size = 11
    
    oSheet.Rows.Cells(4, 1).Font.Bold = True
    
    oSheet.Rows.Cells(5, 1).Formula = CmbCode.Text
    
    oSheet.Rows.Cells(5, 1).Font.Size = 11
    oSheet.Rows.Cells(5, 1).Font.Bold = True
       
    oSheet.Rows.Cells(7, 3) = "Opening"
    oSheet.Range("C7:E7").MergeCells = True
    oSheet.Range("C7:E7").Font.Bold = True
    oSheet.Cells(7, 3).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 3).VerticalAlignment = xlCenter
     
    oSheet.Rows.Cells(7, 6) = "Plus Purchase       "
    oSheet.Range("F7:H7").MergeCells = True
    oSheet.Range("F7:H7").Font.Bold = True
    oSheet.Cells(7, 6).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 6).VerticalAlignment = xlCenter
    
    oSheet.Rows.Cells(7, 9) = "Total Stock"
    oSheet.Range("I7:K7").MergeCells = True
    oSheet.Range("I7:K7").Font.Bold = True
    oSheet.Cells(7, 9).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 9).VerticalAlignment = xlCenter
     
    oSheet.Rows.Cells(7, 12) = "Less Sales"
    oSheet.Range("L7:N7").MergeCells = True
    oSheet.Range("L7:N7").Font.Bold = True
    oSheet.Cells(7, 12).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 12).VerticalAlignment = xlCenter
     
    oSheet.Rows.Cells(7, 15) = "Final Stock"
    oSheet.Range("O7:Q7").MergeCells = True
    oSheet.Range("O7:Q7").Font.Bold = True
    oSheet.Cells(7, 15).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 15).VerticalAlignment = xlCenter
    
    oSheet.Rows.Cells(7, 18) = "Profit/Loss"
    oSheet.Range("R7:R7").MergeCells = True
    oSheet.Range("R7:R7").Font.Bold = True
    oSheet.Cells(7, 18).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 18).VerticalAlignment = xlCenter
    
    
    oSheet.Cells(7, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 6).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 7).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 8).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 9).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 10).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 11).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 12).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 13).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 14).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 15).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 16).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 17).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 18).Borders.LineStyle = xlContinuous
    
    y = 8
    oSheet.Rows.Cells(y, 1) = "Script Code"
    oSheet.Rows.Cells(y, 2) = "Script Name"
    oSheet.Rows.Cells(y, 3) = "Qty"
    oSheet.Rows.Cells(y, 4) = "O.Rate"
    oSheet.Rows.Cells(y, 5) = "Amt"
    oSheet.Rows.Cells(y, 6) = "Qty"
    oSheet.Rows.Cells(y, 7) = "Avg. Pur.Rate"
    oSheet.Rows.Cells(y, 8) = "Amt "
    oSheet.Rows.Cells(y, 9) = "Qty"
    oSheet.Rows.Cells(y, 10) = "Rate"
    oSheet.Rows.Cells(y, 11) = "Amt"
    oSheet.Rows.Cells(y, 12) = "Qty"
    oSheet.Rows.Cells(y, 13) = "Avg. Sales Rate"
    oSheet.Rows.Cells(y, 14) = "Amt"
    oSheet.Rows.Cells(y, 15) = "Qty"
    oSheet.Rows.Cells(y, 16) = "Fifo Rate"
    oSheet.Rows.Cells(y, 17) = "Amt"
    oSheet.Rows.Cells(y, 18) = "Amt"
    'oSheet.Rows.Cells(y, 19) = "Total Div. Amt"
    'oSheet.Rows.Cells(y, 20) = "Div. Yield"
    
    
    oSheet.Cells(y, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 6).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 7).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 8).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 9).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 10).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 11).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 12).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 13).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 14).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 15).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 16).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 17).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 18).Borders.LineStyle = xlContinuous
    'oSheet.Cells(y, 19).Borders.LineStyle = xlContinuous
    'oSheet.Cells(y, 20).Borders.LineStyle = xlContinuous
    
    mCols = 9
    
If mRs.EOF <> True Then
    Do While mRs.EOF <> True
        
        If ProgressBar1.Value >= 90 Then
            ProgressBar1.Value = 90
        Else
            ProgressBar1.Value = ProgressBar1.Value + 1
        End If
        oSheet.Cells(mCols, 1) = mRs!COde
        oSheet.Cells(mCols, 2) = mRs!Name
        oSheet.Cells(mCols, 3) = mRs!OPQty
        oSheet.Cells(mCols, 4) = mRs!OpRate
        oSheet.Cells(mCols, 5) = mRs!OPAmt
        oSheet.Cells(mCols, 6) = mRs!PurchQty
        oSheet.Cells(mCols, 7) = mRs!PurchRate
        oSheet.Cells(mCols, 8) = mRs!PurchAmt
        
        
        
        
        oSheet.Cells(mCols, 9) = Val(mRs!OPQty) + Val(mRs!PurchQty)
        oSheet.Cells(mCols, 11) = Val(mRs!OPAmt) + Val(mRs!PurchAmt)
        If oSheet.Cells(mCols, 11).Value <> 0 Then
            oSheet.Cells(mCols, 10) = oSheet.Cells(mCols, 11).Value / oSheet.Cells(mCols, 9).Value
        End If
        oSheet.Cells(mCols, 12) = Val(mRs!SalesQty)
        oSheet.Cells(mCols, 13) = Val(mRs!SalesRate)
        oSheet.Cells(mCols, 14) = Val(mRs!salesAmt)
        
        oSheet.Cells(mCols, 15) = oSheet.Cells(mCols, 9).Value - oSheet.Cells(mCols, 12).Value
        
        Dim mFiforate As Double
        
        mFiforate = FindValue("Select Top 1 isnull(FifoRate,0) From Itemdetail Where code = '" + mRs!COde + "'")
        oSheet.Cells(mCols, 17) = oSheet.Cells(mCols, 15).Value * mFiforate
        
        If oSheet.Cells(mCols, 15).Value <> 0 Then
            oSheet.Cells(mCols, 16) = oSheet.Cells(mCols, 17).Value / oSheet.Cells(mCols, 15).Value
        End If
        
        oSheet.Cells(mCols, 18) = Val(mRs!salesAmt) - Val(mRs!PurchAmt)
        
        Dim mDiv As String
        
        'mDiv = CStr(FindValue("select isnull(SUM(Debit),0) From Ledger Inner Join AddOnBR On AddonBr.Branch =Ledger.Branch and AddonBr.Type = Ledger.Type and AddonBR.Prefix = Ledger.Prefix And AddonBR.Srl = Ledger.Srl Where Ledger.DocDate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And  '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' And LEFT(F002,6) = '" + mRs!COde + "'"))
       
       ' oSheet.Cells(mCols, 19) = Val(mDiv)
       ' If Val(mDiv) <> 0 Then oSheet.Cells(mCols, 20) = Val(mDiv) / Val(oSheet.Cells(mCols, 17).Value)
        
        oSheet.Cells(mCols, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 4).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 5).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 6).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 7).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 8).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 9).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 10).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 11).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 12).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 13).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 14).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 15).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 16).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 17).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 18).Borders.LineStyle = xlContinuous
        'oSheet.Cells(mCols, 19).Borders.LineStyle = xlContinuous
        'oSheet.Cells(mCols, 20).Borders.LineStyle = xlContinuous
        
        mCols = mCols + 1
        mRs.MoveNext
    Loop
End If
mRs.Close

        oSheet.Cells(mCols, 1) = "TOTAL "
        oSheet.Cells(mCols, 1).Font.Bold = True
        oSheet.Cells(mCols, 3) = "=SUM(C9:C" & mCols - 1 & ")"
        oSheet.Cells(mCols, 3).Font.Bold = True
        oSheet.Cells(mCols, 5) = "=SUM(E9:E" & mCols - 1 & ")"
        oSheet.Cells(mCols, 5).Font.Bold = True
        oSheet.Cells(mCols, 6) = "=SUM(F9:F" & mCols - 1 & ")"
        oSheet.Cells(mCols, 6).Font.Bold = True
        oSheet.Cells(mCols, 8) = "=SUM(H9:H" & mCols - 1 & ")"
        oSheet.Cells(mCols, 8).Font.Bold = True
        oSheet.Cells(mCols, 9) = "=SUM(I9:I" & mCols - 1 & ")"
        oSheet.Cells(mCols, 9).Font.Bold = True
        oSheet.Cells(mCols, 11) = "=SUM(K9:K" & mCols - 1 & ")"
        oSheet.Cells(mCols, 11).Font.Bold = True
        oSheet.Cells(mCols, 12) = "=SUM(L9:L" & mCols - 1 & ")"
        oSheet.Cells(mCols, 12).Font.Bold = True
        oSheet.Cells(mCols, 14) = "=SUM(N9:N" & mCols - 1 & ")"
        oSheet.Cells(mCols, 14).Font.Bold = True
        oSheet.Cells(mCols, 15) = "=SUM(O9:O" & mCols - 1 & ")"
        oSheet.Cells(mCols, 15).Font.Bold = True
        oSheet.Cells(mCols, 17) = "=SUM(Q9:Q" & mCols - 1 & ")"
        oSheet.Cells(mCols, 17).Font.Bold = True
        
'        oSheet.Cells(mCols, 19) = "=SUM(S9:S" & mCols - 1 & ")"
'        oSheet.Cells(mCols, 19).Font.Bold = True
'        oSheet.Cells(mCols, 20) = "=SUM(T9:T" & mCols - 1 & ")"
'        oSheet.Cells(mCols, 20).Font.Bold = True


        oSheet.Cells(mCols, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 4).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 5).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 6).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 7).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 8).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 9).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 10).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 11).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 12).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 13).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 14).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 15).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 16).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 17).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 18).Borders.LineStyle = xlContinuous
        'oSheet.Cells(mCols, 19).Borders.LineStyle = xlContinuous
        'oSheet.Cells(mCols, 20).Borders.LineStyle = xlContinuous

ProgressBar1.Value = 100
oSheet.Name = "Plus Profit"
oSheet.Columns("B:R").AutoFit



''''Second Sheet

Set oSheet = oBook.Worksheets(2)
oSheet.Name = "Minus Profit"
SqlString = "select Code,Name,SUM(OPQty) as OpQty,Case When Sum(OPAmt) <>0 then SUM(OPAmt)/SUM(OPQty) else 0 ENd as OpRate," _
            & " SUM(OPAmt) as OpAmt,SUM(PurchQty) as PurchQty,Case When Sum(PurchAmt) <>0 then SUM(PurchAmt)/SUM(PurchQty) else 0 ENd as PurchRate,SUM(PurchAmt) as PurchAmt" _
            & " ,SUM(salesQty) as SalesQty,Case When Sum(SalesAmt) <>0 then SUM(SalesAmt)/SUM(SalesQty) else 0 ENd as SalesRate,SUM(SalesAmt) as SalesAmt From TmpStk" _
            & " Group By Code,Name  Having (Sum(OpQty)+Sum(PurchQty)) - Sum(SalesQty) >0 And  Sum(SalesAmt)-Sum(PurchAmt)<0 Order by Code"

mRs.Open SqlString, mConn, adOpenDynamic, adLockReadOnly
    
   mRows = 2
   If UCase(TxtDataBase.Text) = "TFATDEMO" Then
        oSheet.Rows.Cells(2, 1).Formula = "SURAJ ENTERPRSE PVT. LTD."
   ElseIf UCase(TxtDataBase.Text) = "TFATSIPL001" Then
        oSheet.Rows.Cells(2, 1).Formula = "SURAJ IMPEX PVT LTD"
   ElseIf UCase(TxtDataBase.Text) = "TFATDSPL001" Then
        oSheet.Rows.Cells(2, 1).Formula = "DINESH STAINLESS PVT LTD"
   ElseIf UCase(TxtDataBase.Text) = "TFATNMJ001" Then
        oSheet.Rows.Cells(2, 1).Formula = "NISHA MAHESH JAIN"
   End If
    oSheet.Rows.Cells(2, 1).Font.Size = 11
    oSheet.Rows.Cells(2, 1).Font.Bold = True
    
    
    oSheet.Rows.Cells(3, 1).Formula = "From Date : " + Format(FromDate.Value, "DD/MM/YYYY") + " To Date : " + Format(ToDate.Value, "DD/MM/YYYY")
    oSheet.Rows.Cells(3, 1).Font.Size = 11
    oSheet.Rows.Cells(3, 1).Font.Bold = True
    
    oSheet.Rows.Cells(4, 1).Formula = "Script wise Purchase\Sales"
    
    oSheet.Rows.Cells(4, 1).Font.Size = 11
    
    oSheet.Rows.Cells(4, 1).Font.Bold = True
    
    oSheet.Rows.Cells(5, 1).Formula = CmbCode.Text
    
    oSheet.Rows.Cells(5, 1).Font.Size = 11
    oSheet.Rows.Cells(5, 1).Font.Bold = True
       
    oSheet.Rows.Cells(7, 3) = "Opening"
    oSheet.Range("C7:E7").MergeCells = True
    oSheet.Range("C7:E7").Font.Bold = True
    oSheet.Cells(7, 3).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 3).VerticalAlignment = xlCenter
     
    oSheet.Rows.Cells(7, 6) = "Plus Purchase       "
    oSheet.Range("F7:H7").MergeCells = True
    oSheet.Range("F7:H7").Font.Bold = True
    oSheet.Cells(7, 6).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 6).VerticalAlignment = xlCenter
    
    oSheet.Rows.Cells(7, 9) = "Total Stock"
    oSheet.Range("I7:K7").MergeCells = True
    oSheet.Range("I7:K7").Font.Bold = True
    oSheet.Cells(7, 9).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 9).VerticalAlignment = xlCenter
     
    oSheet.Rows.Cells(7, 12) = "Less Sales"
    oSheet.Range("L7:N7").MergeCells = True
    oSheet.Range("L7:N7").Font.Bold = True
    oSheet.Cells(7, 12).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 12).VerticalAlignment = xlCenter
     
    oSheet.Rows.Cells(7, 15) = "Final Stock"
    oSheet.Range("O7:Q7").MergeCells = True
    oSheet.Range("O7:Q7").Font.Bold = True
    oSheet.Cells(7, 15).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 15).VerticalAlignment = xlCenter
    
    oSheet.Rows.Cells(7, 18) = "Profit/Loss"
    oSheet.Range("R7:R7").MergeCells = True
    oSheet.Range("R7:R7").Font.Bold = True
    oSheet.Cells(7, 18).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 18).VerticalAlignment = xlCenter
    
    
    oSheet.Cells(7, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 6).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 7).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 8).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 9).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 10).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 11).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 12).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 13).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 14).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 15).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 16).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 17).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 18).Borders.LineStyle = xlContinuous
    'oSheet.Cells(7, 19).Borders.LineStyle = xlContinuous
    'oSheet.Cells(7, 20).Borders.LineStyle = xlContinuous
    y = 8
    oSheet.Rows.Cells(y, 1) = "Script Code"
    oSheet.Rows.Cells(y, 2) = "Script Name"
    oSheet.Rows.Cells(y, 3) = "Qty"
    oSheet.Rows.Cells(y, 4) = "O.Rate"
    oSheet.Rows.Cells(y, 5) = "Amt"
    oSheet.Rows.Cells(y, 6) = "Qty"
    oSheet.Rows.Cells(y, 7) = "Avg. Pur.Rate"
    oSheet.Rows.Cells(y, 8) = "Amt "
    oSheet.Rows.Cells(y, 9) = "Qty"
    oSheet.Rows.Cells(y, 10) = "Rate"
    oSheet.Rows.Cells(y, 11) = "Amt"
    oSheet.Rows.Cells(y, 12) = "Qty"
    oSheet.Rows.Cells(y, 13) = "Avg. Sales Rate"
    oSheet.Rows.Cells(y, 14) = "Amt"
    oSheet.Rows.Cells(y, 15) = "Qty"
    oSheet.Rows.Cells(y, 16) = "Fifo Rate"
    oSheet.Rows.Cells(y, 17) = "Amt"
    oSheet.Rows.Cells(y, 18) = "Amt"
    'oSheet.Rows.Cells(y, 19) = "Total Div. Amt"
    'oSheet.Rows.Cells(y, 20) = "Div. Yield"
    
    
    oSheet.Cells(y, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 6).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 7).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 8).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 9).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 10).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 11).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 12).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 13).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 14).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 15).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 16).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 17).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 18).Borders.LineStyle = xlContinuous
    'oSheet.Cells(y, 19).Borders.LineStyle = xlContinuous
    'oSheet.Cells(y, 20).Borders.LineStyle = xlContinuous
    
    mCols = 9
    
If mRs.EOF <> True Then
    Do While mRs.EOF <> True
        
        If ProgressBar1.Value >= 90 Then
            ProgressBar1.Value = 90
        Else
            ProgressBar1.Value = ProgressBar1.Value + 1
        End If
        oSheet.Cells(mCols, 1) = mRs!COde
        oSheet.Cells(mCols, 2) = mRs!Name
        oSheet.Cells(mCols, 3) = mRs!OPQty
        oSheet.Cells(mCols, 4) = mRs!OpRate
        oSheet.Cells(mCols, 5) = mRs!OPAmt
        oSheet.Cells(mCols, 6) = mRs!PurchQty
        oSheet.Cells(mCols, 7) = mRs!PurchRate
        oSheet.Cells(mCols, 8) = mRs!PurchAmt
        
        oSheet.Cells(mCols, 9) = Val(mRs!OPQty) + Val(mRs!PurchQty)
        oSheet.Cells(mCols, 11) = Val(mRs!OPAmt) + Val(mRs!PurchAmt)
        If oSheet.Cells(mCols, 11).Value <> 0 Then
            oSheet.Cells(mCols, 10) = oSheet.Cells(mCols, 11).Value / oSheet.Cells(mCols, 9).Value
        End If
        oSheet.Cells(mCols, 12) = Val(mRs!SalesQty)
        oSheet.Cells(mCols, 13) = Val(mRs!SalesRate)
        oSheet.Cells(mCols, 14) = Val(mRs!salesAmt)
        
        oSheet.Cells(mCols, 15) = oSheet.Cells(mCols, 9).Value - oSheet.Cells(mCols, 12).Value
        
        'Dim mFiforate As Double
        
        mFiforate = FindValue("Select Top 1 isnull(FifoRate,0) From Itemdetail Where code = '" + mRs!COde + "'")
        oSheet.Cells(mCols, 17) = oSheet.Cells(mCols, 15).Value * mFiforate
        
        If oSheet.Cells(mCols, 15).Value <> 0 Then
            oSheet.Cells(mCols, 16) = oSheet.Cells(mCols, 17).Value / oSheet.Cells(mCols, 15).Value
        End If
        
        oSheet.Cells(mCols, 18) = Val(mRs!salesAmt) - Val(mRs!PurchAmt)
        
        'mDiv = CStr(FindValue("select isnull(SUM(Debit),0) From Ledger Inner Join AddOnBR On AddonBr.Branch =Ledger.Branch and AddonBr.Type = Ledger.Type and AddonBR.Prefix = Ledger.Prefix And AddonBR.Srl = Ledger.Srl Where Ledger.DocDate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And  '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' And LEFT(F002,6) = '" + mRs!COde + "'"))
       
        'oSheet.Cells(mCols, 19) = Val(mDiv)
        'If Val(mDiv) <> 0 Then oSheet.Cells(mCols, 20) = Val(mDiv) / Val(oSheet.Cells(mCols, 17).Value)
        
        oSheet.Cells(mCols, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 4).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 5).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 6).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 7).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 8).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 9).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 10).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 11).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 12).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 13).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 14).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 15).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 16).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 17).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 18).Borders.LineStyle = xlContinuous
        'oSheet.Cells(mCols, 19).Borders.LineStyle = xlContinuous
        'oSheet.Cells(mCols, 20).Borders.LineStyle = xlContinuous

        
        mCols = mCols + 1
        mRs.MoveNext
    Loop
End If
mRs.Close

        oSheet.Cells(mCols, 1) = "TOTAL "
        oSheet.Cells(mCols, 1).Font.Bold = True
        oSheet.Cells(mCols, 3) = "=SUM(C9:C" & mCols - 1 & ")"
        oSheet.Cells(mCols, 3).Font.Bold = True
        oSheet.Cells(mCols, 5) = "=SUM(E9:E" & mCols - 1 & ")"
        oSheet.Cells(mCols, 5).Font.Bold = True
        oSheet.Cells(mCols, 6) = "=SUM(F9:F" & mCols - 1 & ")"
        oSheet.Cells(mCols, 6).Font.Bold = True
        oSheet.Cells(mCols, 8) = "=SUM(H9:H" & mCols - 1 & ")"
        oSheet.Cells(mCols, 8).Font.Bold = True
        oSheet.Cells(mCols, 9) = "=SUM(I9:I" & mCols - 1 & ")"
        oSheet.Cells(mCols, 9).Font.Bold = True
        oSheet.Cells(mCols, 11) = "=SUM(K9:K" & mCols - 1 & ")"
        oSheet.Cells(mCols, 11).Font.Bold = True
        oSheet.Cells(mCols, 12) = "=SUM(L9:L" & mCols - 1 & ")"
        oSheet.Cells(mCols, 12).Font.Bold = True
        oSheet.Cells(mCols, 14) = "=SUM(N9:N" & mCols - 1 & ")"
        oSheet.Cells(mCols, 14).Font.Bold = True
        oSheet.Cells(mCols, 15) = "=SUM(O9:O" & mCols - 1 & ")"
        oSheet.Cells(mCols, 15).Font.Bold = True
        oSheet.Cells(mCols, 17) = "=SUM(Q9:Q" & mCols - 1 & ")"
        oSheet.Cells(mCols, 17).Font.Bold = True
        
'        oSheet.Cells(mCols, 19) = "=SUM(S9:S" & mCols - 1 & ")"
'        oSheet.Cells(mCols, 19).Font.Bold = True
'        oSheet.Cells(mCols, 20) = "=SUM(T9:T" & mCols - 1 & ")"
'        oSheet.Cells(mCols, 20).Font.Bold = True

        oSheet.Cells(mCols, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 4).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 5).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 6).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 7).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 8).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 9).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 10).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 11).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 12).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 13).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 14).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 15).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 16).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 17).Borders.LineStyle = xlContinuous
        oSheet.Cells(mCols, 18).Borders.LineStyle = xlContinuous
        'oSheet.Cells(mCols, 19).Borders.LineStyle = xlContinuous
        'oSheet.Cells(mCols, 20).Borders.LineStyle = xlContinuous
    
        ProgressBar1.Value = 100
        oSheet.Columns("B:R").AutoFit

oExcel.Visible = True
Unload Me
End Sub

Private Sub CmdSelectAll_Click()

If LstProdGroup.ListCount <> Lcount Then
    Lcount = 0
    Do While LstProdGroup.ListCount <> Lcount
          LstProdGroup.Selected(Lcount) = True
          Lcount = Lcount + 1
    Loop
    CmdSelectAll.Caption = "UnSelect All"
ElseIf LstProdGroup.ListCount = Lcount Then
    Lcount = Lcount - 1
    Do While Lcount <> -1
          If Lcount <> -1 Then
            LstProdGroup.Selected(Lcount) = False
            Lcount = Lcount - 1
          End If
    Loop
    CmdSelectAll.Caption = "Select All"
End If
End Sub

Private Sub Form_Load()
    'Call Main
'    TxtServer.Text = "(local)"
'    TxtDataBase.Text = "TfatDemo"
    ToDate.Value = Now
    FromDate.Value = Now
    Dim mCnn As New ADODB.Connection, nRS As New ADODB.Recordset

    mCnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;pwd=Parmeshwar"
    nRS.Open "Select * from SQLServer", mCnn, adOpenKeyset, adLockPessimistic
    If nRS.EOF <> True Then
        TxtServer.Text = nRS!ServerName
        TxtDataBase.Text = nRS!DatabaseName
    End If
    nRS.Close
    mCnn.Close
    
    Set mConn = Nothing
    mConn.Open "Provider=SQLOLEDB.1;uid=SA;Initial Catalog=" & TxtDataBase.Text & ";Data Source=" & TxtServer.Text & ";Pwd=suc357"
    mConn.CursorLocation = adUseClient
    mRs.Open "Select Name+'-'+Code as Name from itemmaster where flag='G' Order By 1", mConn, adOpenStatic, adLockReadOnly
    CmbCode.Clear
    While mRs.EOF <> True
        CmbCode.AddItem IIf(IsNull(mRs!Name), "  ", mRs!Name)
        mRs.MoveNext
    Wend
    mRs.Close
End Sub


Public Function FindValue(ByVal xsqlstr As String)
    FindValue = ""
    mRs1.CursorLocation = adUseClient
    mRs1.Open xsqlstr, mConn, adOpenStatic, adLockReadOnly, adCmdText
    If mRs1.RecordCount > 0 Then FindValue = mRs1.Fields(0)
    mRs1.Close
End Function
