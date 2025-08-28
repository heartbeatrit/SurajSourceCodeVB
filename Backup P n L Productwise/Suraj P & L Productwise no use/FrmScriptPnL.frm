VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form FrmScriptPnL 
   ClientHeight    =   4620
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
   ScaleHeight     =   4620
   ScaleWidth      =   7575
   StartUpPosition =   3  'Windows Default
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
      Format          =   91815937
      CurrentDate     =   42427
   End
   Begin ProjetXPButton.XPButton CmdGenerate 
      Height          =   375
      Left            =   5880
      TabIndex        =   4
      Top             =   3840
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      Caption         =   "Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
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
      Format          =   91815937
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

oExcel.Visible = True
Set oBook = oExcel.Workbooks.Add
Set oSheet = oBook.Worksheets(1)
mCount = 0
xGrpCode = "'" + Mid(CmbCode.Text, 1, InStr(1, CmbCode.Text, "-") - 1) + "'"
If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempStock'") <> "" Then mConn.Execute "DROP TABLE xTempStock"
If FindValue("SELECT name FROM SYSOBJECTS WHERE name='Abc'") <> "" Then mConn.Execute "DROP TABLE Abc"

mConn.Execute "SELECT * INTO xTempStock from Stock WHERE code in (" & xGrpCode & ") "


If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempGroup'") <> "" Then mConn.Execute "DROP TABLE xTempGroup"

SqlString = "Select * into xTempGroup From ( Select Top 1 dateadd(d,-1,'" + Format(FromDate.Value, "DD-MMM-YYYY") + "') as Docdate,  (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
SqlString = SqlString + " (select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS OpeningAmt, "
SqlString = SqlString + " (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0) AS OpeningQty, "
SqlString = SqlString + " 0  AS PurchaseAmt,  0  AS PurchaseQty, 0 AS SalesAmt, 0  AS SalesQty,0  as [Gross Profit Amt], (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)"
SqlString = SqlString + "   AS ClosingQty, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
SqlString = SqlString + "(select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS ClosingAmt  from xTempStock"
SqlString = SqlString + " INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where "
SqlString = SqlString + " xTempStock.code in (" & xGrpCode & ")  "

SqlString = SqlString + "  Union All  select xtempstock.Docdate,"
SqlString = SqlString + " 0  AS OpeningAmt,"
SqlString = SqlString + " 0 AS OpeningQty,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * rate, 2) ELSE 0 END)  AS PurchaseAmt,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty , 2) ELSE 0 END)  AS PurchaseQty,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 * rate, 2) ELSE 0 END)  AS SalesAmt,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 , 2) ELSE 0 END)  AS SalesQty,0 as [Gross Profit Amt],"
SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' THEN round(abs(qty) , 2) ELSE 0 END)  AS ClosingQty,"
SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' THEN round(abs(qty) * itemrates.fiforate, 2) ELSE 0 END)  AS ClosingAmt"
SqlString = SqlString + "  from xTempStock INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where xTempStock.code in (" & xGrpCode & ")  And Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And  '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' ) as a    "



mConn.Execute SqlString


Dim mRecordSetNew As New ADODB.Recordset, mPendStock As Double
Dim mClStock As Double
mClStock = Val(FindValue("select sum(isnull(OpeningQty,0)+isnull(PurchaseQty,0) - isnull(SalesQty,0)) from xTempGroup Where OpeningQty<>0"))
mConn.Execute "Update xtempstock set Pending = 0 "
Dim mTotalStock As Double
OpenRsChange mRecordSetNew, "", "", "Select * From xtempStock Where Subtype in ('IA','RP') Order By Docdate Desc", ""
If mRecordSetNew.EOF <> True Then
    mRecordSetNew.MoveFirst
    Do While mRecordSetNew.EOF <> True
        If Val(mPendStock) = 0 Then mPendStock = mRecordSetNew!Qty
        If Val(mPendStock) + Val(mRecordSetNew!Qty) <= Val(mClStock) Then
            If Val(mPendStock) >= Val(mRecordSetNew!Qty) Then
                mRecordSetNew!Pending = Val(mRecordSetNew!Qty)
                mRecordSetNew.Update
                mTotalStock = mTotalStock + mRecordSetNew!Qty
                mPendStock = mPendStock + mRecordSetNew!Qty
            Else
                mRecordSetNew!Pending = Val(mPendStock) - Val(mClStock)
                mRecordSetNew.Update
                mRecordSetNew.MoveLast
            End If
            mRecordSetNew.MoveNext
        Else
            If Val(mClStock) - Val(mTotalStock) <= mRecordSetNew!Qty Then
                mRecordSetNew!Pending = Val(mClStock) - Val(mTotalStock)
            Else
                mRecordSetNew!Pending = mRecordSetNew!Qty
            End If
            mRecordSetNew.Update
            mRecordSetNew.MoveLast
            mRecordSetNew.MoveNext
        End If
        'mRecordSetNew.MoveNext
    Loop
End If
mRecordSetNew.Close

mRows = 3
y = 3


'While mRs1.EOF <> True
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
    y = y + 1
    
    oSheet.Rows.Cells(3, 1).Formula = "From Date : " + Format(FromDate.Value, "DD/MM/YYYY") + " To Date : " + Format(ToDate.Value, "DD/MM/YYYY")
    oSheet.Rows.Cells(3, 1).Font.Size = 11
    oSheet.Rows.Cells(3, 1).Font.Bold = True
    
    oSheet.Rows.Cells(4, 1).Formula = "Script wise Purchase\Sales"
    
    oSheet.Rows.Cells(4, 1).Font.Size = 11
    
    oSheet.Rows.Cells(4, 1).Font.Bold = True
    
    oSheet.Rows.Cells(5, 1).Formula = CmbCode.Text
    
    oSheet.Rows.Cells(5, 1).Font.Size = 11
    oSheet.Rows.Cells(5, 1).Font.Bold = True
    
    oSheet.Rows.Cells(7, 2) = "Opening"
    oSheet.Range("B7:D7").MergeCells = True
    oSheet.Range("B7:D7").Font.Bold = True
    oSheet.Cells(7, 2).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 2).VerticalAlignment = xlCenter
    oSheet.Rows.Cells(7, 5) = "Opening/Purchase"
    oSheet.Cells(7, 5).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 5).VerticalAlignment = xlCenter
    oSheet.Range("E7:G7").MergeCells = True
    oSheet.Range("E7:G7").Font.Bold = True
    oSheet.Rows.Cells(7, 9) = "Sales"
    oSheet.Cells(7, 9).HorizontalAlignment = xlCenter
    oSheet.Cells(7, 9).VerticalAlignment = xlCenter
    oSheet.Range("H7:J7").MergeCells = True
    oSheet.Range("H7:J7").Font.Bold = True
    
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
    
    y = y + 1
    oSheet.Rows.Cells(y + 3, 1) = "Docdate"
    oSheet.Rows.Cells(y + 3, 2) = "Qty"
    oSheet.Rows.Cells(y + 3, 3) = "Rate"
    oSheet.Rows.Cells(y + 3, 4) = "Amount"
    oSheet.Rows.Cells(y + 3, 5) = "Qty"
    oSheet.Rows.Cells(y + 3, 6) = "Rate"
    oSheet.Rows.Cells(y + 3, 7) = "Amount"
    oSheet.Rows.Cells(y + 3, 8) = "Qty"
    oSheet.Rows.Cells(y + 3, 9) = "Rate"
    oSheet.Rows.Cells(y + 3, 10) = "Amount"
    oSheet.Rows.Cells(y + 3, 11) = "Closing Qty"
    oSheet.Rows.Cells(y + 3, 12) = "Gross Profit"
    oSheet.Rows.Cells(y + 3, 13) = "FIFO Purch Value"
    oSheet.Rows.Cells(y + 3, 14) = "FIFO Profit"
    
    oSheet.Cells(y + 3, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 6).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 7).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 8).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 9).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 10).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 11).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 12).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 13).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 3, 14).Borders.LineStyle = xlContinuous
    oSheet.Rows(y + 3).Font.Bold = True
    
    Dim mPQty As Double, mNetamt As Double
    
    mPQty = 0
    mNetamt = 0
    
    SqlString = " select Top 1 dateadd(d,-1,'" + Format(FromDate.Value, "DD-MMM-YYYY") + "') as Docdate, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
    SqlString = SqlString + " (select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS OpeningAmt, "
    SqlString = SqlString + " (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0) AS OpeningQty, "
    SqlString = SqlString + " 0  AS PurchaseAmt,  0  AS PurchaseQty, 0 AS SalesAmt, 0  AS SalesQty,0  as [Gross Profit Amt], (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)"
    SqlString = SqlString + "   AS ClosingQty, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
    SqlString = SqlString + "(select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS ClosingAmt  from xTempStock"
    SqlString = SqlString + " INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where  "
    SqlString = SqlString + " xTempStock.code in (" & xGrpCode & ")"
    
    SqlString = SqlString + " Union All select xtempstock.Docdate,"
    SqlString = SqlString + " 0  AS OpeningAmt,"
    SqlString = SqlString + " 0 AS OpeningQty,"
    SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * rate, 2) ELSE 0 END)  AS PurchaseAmt,"
    SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty , 2) ELSE 0 END)  AS PurchaseQty,"
    SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 * rate, 2) ELSE 0 END)  AS SalesAmt,"
    SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 , 2) ELSE 0 END)  AS SalesQty,0  as [Gross Profit Amt],"
    SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A'  THEN round(qty , 2) ELSE 0 END)  AS ClosingQty,"
    SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A'  THEN round(qty * itemrates.fiforate, 2) ELSE 0 END)  AS ClosingAmt"
    SqlString = SqlString + "  from xTempStock INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where xTempStock.code in   (" & xGrpCode & ")  And Docdate between  '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and '" + Format(ToDate.Value, "DD-MMM-YYYY") + "'  order by 1"
    
    mRs.Open SqlString, mConn, adOpenStatic, adLockReadOnly
                            
    mRs.MoveFirst
    y = y + 4
    Dim i As Integer
    i = 1
    While mRs.EOF <> True
           For X = 0 To mRs.RecordCount
                If mRs.EOF <> True Then
                    'If mRs1.Fields(0).Value = mRs!productgroup Then
                    Dim mTQty As Double
                        For mCols = 0 To 12
                            If mCols = 9 Then
                                If Val(mRs.Fields("SalesQty")) <> 0 Then
                                    Dim mStr As String
                                   'If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'Pending'") = "" Then
                                   '     mConn.Execute "Alter Table xTempGroup Add Pending Money"
                                   '     mConn.Execute "Update xTempGroup Set Pending = Case When PurchaseQty + abs(SalesQty) = 0 then OpeningQty Else PurchaseQty ENd"
                                   'End If
                                   mTQty = mRs.Fields("SalesQty")
                                  ' mNetamt = 0
                                   mStr = "Select * From xTempGroup Where (cast(PurchaseQty as Money) <>0 or cast(OpeningQty as Money)<>0) and Docdate <='" & Format(mRs.Fields(0), "DD-MMM-YYYY") & "' and Pending>0 Order By Docdate"
                                   Dim Abc As New ADODB.Recordset
                                   Abc.Open mStr, mConn, adOpenDynamic, adLockReadOnly
                                   If Abc.RecordCount <> 0 Then
                                    Abc.MoveFirst
                                        Do While Abc.EOF <> True
                                            If Val(mTQty) >= Val(Abc.Fields("Pending")) Then
                                                mPQty = Val(Abc.Fields("Pending"))
                                                    If Val(Abc.Fields("Pending")) <> Val(Abc.Fields("PurchaseQty")) And Val(Abc.Fields("PurchaseAmt")) <> 0 Then
                                                        Dim mRit As String
                                                        mRit = Val(Abc.Fields("PurchaseAmt")) / IIf(Abc!PurchaseQty = 0, 1, Val(Abc.Fields("PurchaseQty")))
                                                        mNetamt = mNetamt + Round(Val(Abc.Fields("Pending")) * Val(mRit), 2)
                                                        mNetamt = mNetamt + IIf(Val(Abc.Fields("PurchaseAmt")) = 0, Val(Abc.Fields("OpeningAmt")), 0)
                                                    ElseIf Val(Abc.Fields("Pending")) = Val(Abc.Fields("PurchaseQty")) And Val(Abc.Fields("PurchaseAmt")) <> 0 Then
                                                        mRit = Val(Abc.Fields("PurchaseAmt")) / IIf(Abc!PurchaseQty = 0, 1, Val(Abc.Fields("PurchaseQty")))
                                                        mNetamt = mNetamt + Round(Val(Abc.Fields("Pending")) * Val(mRit), 2)
                                                        mNetamt = mNetamt + IIf(Val(Abc.Fields("PurchaseAmt")) = 0, Val(Abc.Fields("OpeningAmt")), 0)
                                                    ElseIf Val(Abc.Fields("PurchaseAmt")) = 0 Then
                                                        mRit = Val(Abc.Fields("OpeningAmt")) / IIf(Abc!OpeningQty = 0, 1, Val(Abc.Fields("OpeningQty")))
                                                        mNetamt = Round(Val(Abc.Fields("Pending")) * Val(mRit), 2)
                                                    End If
                                                    mConn.Execute "Update xTempGroup Set Pending = Pending-" & mPQty & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "' And PurchaseAmt = " & Abc!PurchaseAmt & " And SalesQty = 0"
                                                    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
                                                         mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                    Else
                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                    End If
                                                
                                                    mTQty = mTQty - mPQty
                                                    If Val(mRs.Fields("SalesQty")) <= Val(Abc.Fields("Pending")) Then
                                                            Abc.MoveLast
                                                    End If
                                            ElseIf Val(mTQty) < Val(Abc.Fields("Pending")) Then
                                                mPQty = Val(Abc.Fields("Pending")) - Val(mTQty)
                                                Dim mP As Double
                                                mP = Val(Abc.Fields("Pending")) - Val(mPQty)
                                                Dim a As String
                                                    If Val(Abc.Fields("PurchaseAmt")) <> 0 Then
                                                       mRit = Val(Abc.Fields("PurchaseAmt")) / IIf(Abc!PurchaseQty = 0, 1, Val(Abc.Fields("PurchaseQty")))
                                                       If mNetamt <> 0 Then
                                                            mNetamt = mNetamt + Round(Val(mTQty) * Val(mRit), 2)
                                                       Else
                                                            mNetamt = Round(Val(mRs.Fields("SalesQty")) * Val(mRit), 2)
                                                       End If
                                                    Else
                                                       mNetamt = IIf(Val(Abc.Fields("PurchaseAmt")) = 0, Abs(Val(mRs.Fields("SalesQty"))) * Val(Abc.Fields("OpeningAmt")) / Val(Abc.Fields("OpeningQty")), 0)
                                                    End If
                                                    mConn.Execute "Update xTempGroup Set Pending  = Pending-" & mP & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & "  And SalesQty = 0"
                                                    mTQty = mTQty - mP
                                                    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
                                                         mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                    Else
                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                    End If
                                                    Abc.MoveLast
                                            End If
                                            i = i + 1
                                            Abc.MoveNext
                                        Loop
                                    End If
                                    Abc.Close
                                Else
                                    mNetamt = 0
                                End If
                                oSheet.Rows.Cells(y, 13).Formula = IIf(Val(mRs!SalesQty) <> 0, Val(mNetamt), 0)
                                oSheet.Rows.Cells(y, 14).Formula = IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt))
                                oSheet.Rows.Cells(y, 14).NumberFormat = "####0.00"
                                mNetamt = 0
                                'oSheet.Rows.Cells(y, 15).Formula = mRs!ClosingQty
                            End If
                            If mCols = 2 Then
                                    If y = 9 Then
                                        If mRs.Fields("OpeningQty") <> 0 Then
                                            oSheet.Rows.Cells(y, 6).Formula = IIf(mRs.Fields("OpeningQty") = 0, 0, Val(Val(mRs.Fields("OpeningAmt")) / Val(mRs.Fields("OpeningQty"))))
                                        Else
                                            oSheet.Rows.Cells(y, 6).Formula = 0
                                        End If
                                    Else
                                        oSheet.Rows.Cells(y, 6).Formula = ""
                                    End If
                            ElseIf mCols = 3 Then
                                    If y = 9 Then
                                        oSheet.Rows.Cells(y, 7).Formula = FormatNumber(mRs.Fields("OpeningAmt").Value)
                                    Else
                                        oSheet.Rows.Cells(y, 7).Formula = ""
                                    End If
                            ElseIf mCols = 1 Then
                                If y = 9 Then
                                    oSheet.Rows.Cells(y, 5).Formula = FormatNumber(mRs.Fields("OpeningQty").Value)
                                    'oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                Else
                                    oSheet.Rows.Cells(y, 5).Formula = ""
                                End If
                            
                            ElseIf mCols = 4 Then
                                If y <> 9 Then
                                If Val(mRs.Fields(4).Value) = 0 Then
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = ""
                                Else
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = FormatNumber(mRs!PurchaseQty)
                                    oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                End If
                                End If
                            ElseIf mCols = 5 Then
                                If y <> 9 Then
                                    If Val(mRs.Fields(4).Value) = 0 Then
                                        oSheet.Rows.Cells(y, mCols + 1).Formula = ""
                                    Else
                                        oSheet.Rows.Cells(y, mCols + 1).Formula = Round(Val(mRs!PurchaseAmt) / Val(mRs!PurchaseQty), 2)
                                        oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                    End If
                                End If
                            ElseIf mCols = 6 Then
                                    If y <> 9 Then
                                 
                                        oSheet.Rows.Cells(y, mCols + 1).Formula = FormatNumber(mRs!PurchaseAmt)
                                        oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                    End If
                                
                            ElseIf mCols = 7 Then
                                If Val(mRs.Fields(6)) <> 0 Then
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = FormatNumber(mRs!SalesQty)
                                    oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                Else
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = ""
                                End If
                            ElseIf mCols = 8 Then
                                If Val(mRs.Fields(6)) <> 0 Then
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = Round((mRs!SalesAmt) / FormatNumber(mRs!SalesQty), 2)
                                    oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                End If
                            ElseIf mCols = 9 Then
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = FormatNumber(mRs!SalesAmt)
                                    oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                            ElseIf mCols = 11 Then
                                If y = 9 Then
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = "=D9"
                                    oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                Else
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = "=L" & y - 1 & " + G" & y & " -J" & y & ""
                                    oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                End If
                            ElseIf mCols = 10 Then
                                If y = 9 Then
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = "=E9"
                                    oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                Else
                                    oSheet.Rows.Cells(y, mCols + 1).Formula = "=K" & y - 1 & " + E" & y & " -H" & y & ""
                                    oSheet.Rows.Cells(y, mCols + 1).NumberFormat = "_(###0.00_);_((###0.00);_(""-""??_);_(@_)"
                                    
                                End If
                            ElseIf mCols = 12 Then
                                    'oSheet.Rows.Cells(y, mCols + 1).Formula = Val(mNetamt)
                            ElseIf mCols = 0 Then
                                oSheet.Rows.Cells(y, mCols + 1).Formula = mRs.Fields("Docdate").Value
                            End If
                            oSheet.Cells(y, mCols + 1).Borders.LineStyle = xlContinuous
                            oSheet.Cells(y, mCols + 2).Borders.LineStyle = xlContinuous
                        Next
                        y = y + 1
                    'Else
                    '    mRs.MoveNext
                    'End If
                    If mRs.EOF <> True Then
                       mRs.MoveNext
                    End If
                End If
           
           Next
        
    Wend
'mRs1.MoveNext
'Wend

'Application.StatusBar = FormatNumber(oSheet.Range("J8:J" & y - 1 & ""), "0.00")
'oSheet.Cells(y - 1, 11).NumberFormat = "#######"
'oSheet.Cells(y - 1, 10).NumberFormat = "#######"

oSheet.Cells(y, 2) = "=Sum(B8:B" & y - 1 & ")"
'oSheet.Cells(y, 3) = "=Sum(C9:C" & y - 1 & ")"
oSheet.Cells(y, 4) = "=Sum(D9:D" & y - 1 & ")"
oSheet.Cells(y, 5) = "=Sum(E8:E" & y - 1 & ")"
'oSheet.Cells(y, 6) = "=Sum(F9:F" & y - 1 & ")"
oSheet.Cells(y, 7) = "=Sum(G9:G" & y - 1 & ")"
oSheet.Cells(y, 8) = "=Sum(H8:H" & y - 1 & ")"
'oSheet.Cells(y, 9) = "=Sum(I9:I" & y - 1 & ")"
oSheet.Cells(y, 10) = "=Sum(J9:J" & y - 1 & ")"

oSheet.Cells(y, 14) = "=Sum(N9:N" & y - 1 & ")"
oSheet.Cells(y, 14).Font.Bold = True



 
oSheet.Cells(y + 1, 10) = "Closing stock :"
oSheet.Cells(y + 1, 10).Font.Bold = True
oSheet.Cells(y + 1, 11).Font.Bold = True
oSheet.Cells(y + 1, 11) = oSheet.Cells(y - 1, 11).Value


Dim mRecordSet As New ADODB.Recordset, mClAmt As Double
If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'Pending'") = "" Then
                                        mConn.Execute "Alter Table xTempGroup Add Pending Money"
                                        mConn.Execute "Update xTempGroup Set Pending = Case When PurchaseQty + abs(SalesQty) = 0 then OpeningQty Else PurchaseQty End"
                                   End If
mStr = "Select Sum(isnull(Pending,0))*isnull((select Top  1 Fiforate from Itemdetail Where Code = " + xGrpCode + "),0) as A from xtempgroup Where pending > 0"
mRecordSet.Open mStr, mConn, adOpenDynamic, adLockReadOnly
If mRecordSet.EOF <> True Then
    mClAmt = IIf(IsNull(mRecordSet.Fields(0)) = True, 0, mRecordSet.Fields(0))
End If
mRecordSet.Close


oSheet.Cells(y + 2, 9) = oSheet.Cells(y - 1, 11).Value
oSheet.Cells(y + 2, 9).Font.Bold = True
oSheet.Cells(y + 2, 10).Font.Bold = True
If mClAmt <> 0 Then
    oSheet.Cells(y + 2, 10) = Round(mClAmt / Val(oSheet.Cells(y - 1, 11).Value), 2)
Else
    oSheet.Cells(y + 2, 10) = 0
End If

oSheet.Cells(y + 2, 11).Font.Bold = True
oSheet.Cells(y + 2, 11) = mClAmt



oSheet.Cells(y + 1, 1).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 2).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 3).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 4).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 5).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 6).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 7).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 8).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 9).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 10).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 11).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 12).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 13).Borders.LineStyle = xlContinuous
oSheet.Cells(y + 1, 14).Borders.LineStyle = xlContinuous

oSheet.Cells(y, 2).Font.Bold = True
oSheet.Cells(y, 3).Font.Bold = True
oSheet.Cells(y, 4).Font.Bold = True
oSheet.Cells(y, 5).Font.Bold = True
oSheet.Cells(y, 6).Font.Bold = True
oSheet.Cells(y, 7).Font.Bold = True
oSheet.Cells(y, 8).Font.Bold = True
oSheet.Cells(y, 9).Font.Bold = True
oSheet.Cells(y, 10).Font.Bold = True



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
    
oSheet.Columns.AutoFit
oSheet.Range("A1").ColumnWidth = 10.57
oSheet.Columns("L").Hidden = True
'oSheet.Columns("M").Hidden = True
'oSheet.Columns("N").Hidden = True
oSheet.Columns("B").Hidden = True
oSheet.Columns("C").Hidden = True
oSheet.Columns("D").Hidden = True
oSheet.Protect "Abc"
'mRs.Close
'mRs1.Close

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
    mConn.Open "Provider=SQLOLEDB.1;uid=SA;Initial Catalog=" & TxtDataBase.Text & ";Data Source=" & TxtServer.Text & " "
    mConn.CursorLocation = adUseClient
    mRs.Open "Select Code+'-'+Name as Name from itemmaster where flag='L' Order By Code", mConn, adOpenStatic, adLockReadOnly
    CmbCode.Clear
    While mRs.EOF <> True
        CmbCode.AddItem IIf(IsNull(mRs!Name), "  ", mRs!Name)
        mRs.MoveNext
    Wend
    mRs.Close
End Sub


Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    mRs1.CursorLocation = adUseClient
    mRs1.Open xSqlstr, mConn, adOpenStatic, adLockReadOnly, adCmdText
    If mRs1.RecordCount > 0 Then FindValue = mRs1.Fields(0)
    mRs1.Close
End Function
Public Function OpenRsChange(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), mConn, adOpenKeyset, adLockOptimistic, adCmdText
End Function

