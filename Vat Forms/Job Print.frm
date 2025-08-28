VERSION 5.00
Begin VB.Form Form1 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3030
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "&Print"
      Height          =   555
      Left            =   1080
      TabIndex        =   0
      Top             =   1920
      Width           =   2295
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mConnData As New ADODB.Connection, mConnTfat As New ADODB.Connection
Public mRs As New ADODB.Recordset
Public nTfat As String, Server As String, Database As String, mSqlStr As String
Public gBranch As String, gYearcode As String, gType As String, gPrefix As String, gSrl As String
Private Sub Command1_Click()
            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            OExcel.Visible = False
            Set oBook = OExcel.Workbooks.Add
            'Add data to cells of the first worksheet in the new workbook
            Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("B2:K2").Select
            Selection.Merge
            oSheet.Rows.Cells(2, 2).Formula = ""
            oSheet.Rows.Cells(2, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(2, 2).Formula = "A N N E X U R E VI"
            oSheet.Range("B2:K2").Font.Size = "14"
            
            oSheet.Range("B3:K3").Select
            Selection.Merge
            oSheet.Rows.Cells(3, 2).Formula = ""
            oSheet.Rows.Cells(3, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(3, 2).Formula = "Subsidiary Challan (in Original for Buyer)"
            
            oSheet.Range("B4:K4").Select
            Selection.Merge
            oSheet.Rows.Cells(4, 2).Formula = ""
            oSheet.Rows.Cells(4, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(4, 2).Formula = "FOR SENDING GOODS IN PIECEMEAL"
            
            oSheet.Range("B6:K6").Select
            Selection.Merge
            oSheet.Rows.Cells(6, 2).Formula = ""
            oSheet.Rows.Cells(6, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(6, 2).Formula = "Knack Packaging"
            oSheet.Range("B6:K6").Font.Size = "16"
            
            oSheet.Range("B7:K8").Select
            Selection.Merge
            oSheet.Rows.Cells(7, 2).Formula = ""
            oSheet.Rows.Cells(7, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(7, 2).Formula = " PLOT NO. 58, OPP. AMRUT SPINTEX PVT. LTD. KHATRAJ - KALOL ROAD, KHATRAJ, TA. KALOL, DIST. GANDHINAGAR"
            oSheet.Range("B7:K8").WrapText = True
            
            oSheet.Range("B2:K8").Font.Bold = True
            oSheet.Range("B8:K8").VerticalAlignment = xlCenter
            oSheet.Range("B8:K8").Borders(xlBottom).LineStyle = xlContinuous

            oSheet.Range("B9:K10").Select
            Selection.Merge
            oSheet.Rows.Cells(9, 2).Formula = ""
            oSheet.Rows.Cells(9, 2).HorizontalAlignment = xlLeft
            oSheet.Rows.Cells(9, 2).Formula = " For Movemant of goods from Processor To Manufacture/Another Procesor in Piecemeal under Sub Rule 5a of Rule 4 Of CENVAT Credit Rules, 2002"
            oSheet.Range("B9:K10").WrapText = True
            
            oSheet.Rows.Cells(12, 9).Formula = " Subsidary Challan No : " + gSrl
            
            Dim mPrt As String, mParty As String, mArea As String, mCity As String
            mPrt = findvalue("select party from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'")
            mParty = findvalue("select name from master where code='" + mPrt + "'")
            mArea = findvalue("select area from AddressDetails where code='" + mPrt + "' and sno='0'")
            mCity = findvalue("select City from AddressDetails where code='" + mPrt + "' and sno='0'")
            
            oSheet.Rows.Cells(13, 2).Formula = " 1. Despatched To  :  "
            oSheet.Rows.Cells(13, 4).Formula = mParty
            oSheet.Rows.Cells(14, 4).Formula = findvalue("select Adrl1 from AddressDetails where code='" + mPrt + "' and Sno='0' ")
            oSheet.Rows.Cells(15, 4).Formula = findvalue("select Adrl2 from AddressDetails where code='" + mPrt + "' and Sno='0' ")
            oSheet.Rows.Cells(16, 4).Formula = findvalue("select Name from AreaMaster where code='" + Left(mArea, 6) + "'")
            oSheet.Rows.Cells(17, 4).Formula = findvalue("select Name from AreaMaster where code='" + Left(mCity, 6) + "'")
            
            oSheet.Range("B19:D20").Select
            Selection.Merge
            oSheet.Rows.Cells(19, 2).Formula = ""
            oSheet.Rows.Cells(19, 2).HorizontalAlignment = xlLeft
            oSheet.Rows.Cells(19, 2).VerticalAlignment = xlCenter
            oSheet.Rows.Cells(19, 2).Formula = " 2. Main Challan No. and Date : "
            
            Dim mSrl As String, mBatch As String, mNarr1 As String
            Dim mStr1 As String, mStr2 As String, mStr3 As String, mStr4 As String, mStr5 As String, mStr6 As String, mStr7 As String
            
            mSqlStr = "select * from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
            
            Set mRs = Nothing
            mRs.Open mSqlStr, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mRs1 As New ADODB.Recordset
            z = 0
            Do While mRs.EOF <> True
                mBatch = mRs.Fields("batch")
                mSrl = findvalue("select Srl from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='MAJ' and prefix='" + gPrefix + "' and Batch='" + mBatch + "' and Qty>0")
                mSqlStr = ""
                mSqlStr = "Select * from Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='MAJ' and prefix='" + gPrefix + "' and Srl='" + mSrl + "' and Qty<0"
                mRs1.Open mSqlStr, mConnData, adOpenStatic, adLockReadOnly
                Do While mRs1.EOF <> True
                    mNarr1 = mNarr1 + mRs1.Fields("Narr")
                    mRs1.MoveNext
                Loop
                    If mNarr1 <> "" Then
                        mStr1 = Left(mNarr1, 33)
                        mStr2 = Mid(mNarr1, 34, 33)
                        mStr3 = Mid(mNarr1, 67, 33)
                        mStr4 = Mid(mNarr1, 100, 33)
                        mStr5 = Mid(mNarr1, 133, 33)
                        mStr6 = Mid(mNarr1, 166, 33)
                    End If
                    mNarr1 = ""
                mRs1.Close
                
                mRs.MoveNext
            Loop
            mRs.Close
            
            
            Dim mStr As String
            If mStr1 <> "" Then
                mStr = mStr1
            End If
            If mStr2 <> "" Then
                mStr = mStr + "','" + mStr2
            End If
            If mStr3 <> "" Then
                mStr = mStr + "','" + mStr3
            End If
            If mStr4 <> "" Then
                mStr = mStr + "','" + mStr4
            End If
            If mStr5 <> "" Then
                mStr = mStr + "','" + mStr5
            End If
            If mStr6 <> "" Then
                mStr = mStr + "','" + mStr6
            End If
           
            
            Dim mChln1 As String, mChln2 As String, mChln3 As String, mChln4 As String, mChln5 As String, mChln6 As String
            If mStr1 <> "" Then
                oSheet.Rows.Cells(19, 5).HorizontalAlignment = xlCenter
                mChln1 = findvalue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr1 + "' and qty>0")
                oSheet.Rows.Cells(19, 5).Formula = mChln1
                oSheet.Rows.Cells(20, 5).Formula = findvalue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr1 + "' and qty>0")
                oSheet.Rows.Cells(20, 5).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr2 <> "" Then
                oSheet.Rows.Cells(19, 6).HorizontalAlignment = xlCenter
                mChln2 = findvalue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr2 + "' and qty>0")
                oSheet.Rows.Cells(19, 6).Formula = mChln2
                oSheet.Rows.Cells(20, 6).Formula = findvalue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr2 + "' and qty>0")
                oSheet.Rows.Cells(20, 6).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr3 <> "" Then
                oSheet.Rows.Cells(19, 7).HorizontalAlignment = xlCenter
                mChln3 = findvalue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr3 + "' and qty>0")
                oSheet.Rows.Cells(19, 7).Formula = mChln3
                oSheet.Rows.Cells(20, 7).Formula = findvalue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr3 + "' and qty>0")
                oSheet.Rows.Cells(20, 7).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr4 <> "" Then
                oSheet.Rows.Cells(19, 8).HorizontalAlignment = xlCenter
                mChln4 = findvalue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr4 + "' and qty>0")
                oSheet.Rows.Cells(19, 8).Formula = mChln4
                oSheet.Rows.Cells(20, 8).Formula = findvalue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr4 + "' and qty>0")
                oSheet.Rows.Cells(20, 8).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr5 <> "" Then
                oSheet.Rows.Cells(19, 9).HorizontalAlignment = xlCenter
                mChln5 = findvalue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr5 + "' and qty>0")
                oSheet.Rows.Cells(19, 9).Formula = mChln5
                oSheet.Rows.Cells(20, 9).Formula = findvalue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr5 + "' and qty>0")
                oSheet.Rows.Cells(20, 9).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr6 <> "" Then
                oSheet.Rows.Cells(19, 10).HorizontalAlignment = xlCenter
                mChln6 = findvalue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr6 + "' and qty>0")
                oSheet.Rows.Cells(19, 10).Formula = mChln6
                oSheet.Rows.Cells(20, 10).Formula = findvalue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr6 + "' and qty>0")
                oSheet.Rows.Cells(20, 10).Borders(xlTop).LineStyle = xlContinuous
            End If
            
            Dim mTotQty As String, mUnit As String
            mTotQty = findvalue("select abs(sum(Qty)) from Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'")
            mUnit = findvalue("select top 1 Unit from Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'")
            oSheet.Rows.Cells(22, 2).Formula = " 3. Quantity Dispatched  :  "
            oSheet.Rows.Cells(22, 5).Formula = mTotQty + "  " + mUnit
            oSheet.Rows.Cells(23, 2).Formula = "     (in terms of length and / or weight)"
            
            oSheet.Rows.Cells(25, 3).Formula = "Main Ch.No"
            oSheet.Rows.Cells(25, 5).Formula = "Item Name"
            oSheet.Rows.Cells(25, 9).Formula = "Quantity"
            
            oSheet.Range("C25:C25").Font.Underline = True
            oSheet.Range("E25:E25").Font.Underline = True
            oSheet.Range("I25:I25").Font.Underline = True
            
            mSqlStr = ""
            mSqlStr = "select Abs(Qty) as Qty,I.Name as Name from stock Inner JOin Itemmaster I on I.code=Stock.Code where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and Stock.prefix='" + gPrefix + "' and srl='" + gSrl + "'"
            
            Set mRs = Nothing
            mRs.Open mSqlStr, mConnData, adOpenStatic, adLockReadOnly
            
            Dim mRow As String, TotQty As String
            mTotQty = 0
            Row = 25
            Col = 0
            mRow = Row
            z = 0
            For z = 0 To mRs.RecordCount
                z = z + 1
                For Col = 0 To mRs.Fields.Count
                    If Col = 0 Then
                        If z = 1 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln1
                        ElseIf z = 3 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln2
                        ElseIf z = 5 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln3
                        ElseIf z = 7 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln4
                        ElseIf z = 9 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln5
                        ElseIf z = 11 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln6
                        End If
                        oSheet.Rows.Cells(mRow + 1, 3).HorizontalAlignment = xlCenter
                    ElseIf Col = 1 Then
                        oSheet.Rows.Cells(mRow + 1, 5).Formula = mRs.Fields("Name")
                    ElseIf Col = 2 Then
                        oSheet.Rows.Cells(mRow + 1, 9) = mRs.Fields("Qty")
                        TotQty = Val(TotQty) + Val(mRs.Fields("Qty"))
                    End If
                Next
                mRs.MoveNext
                mRow = Row + 1
            Next
            mRs.Close
            
            oSheet.Rows.Cells(mRow + 2, 8).Formula = "Total"
            oSheet.Rows.Cells(mRow + 2, 9).Formula = Val(TotQty)
            oSheet.Rows.Cells(mRow + 2, 9).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 2, 10).Formula = mUnit
            
            mRow = mRow + 3
            oSheet.Rows.Cells(mRow + 1, 2).Formula = " 4. Nature of Processing Done : " + findvalue("select F004 from AddonIs where Branch='" + gBranch + "' and Yearcode='" + gYearcode + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and srl='" + gSrl + "'")
            
            mRow = mRow + 3
            oSheet.Rows.Cells(mRow + 1, 2).Formula = " 5. Quantity left in balance :"
            oSheet.Rows.Cells(mRow + 2, 2).Formula = "     (in terms of length and / or weight)"
            
            oSheet.Rows.Cells(mRow + 3, 3).Formula = "Main Ch.No"
            oSheet.Rows.Cells(mRow + 3, 5).Formula = "Item Name"
            oSheet.Rows.Cells(mRow + 3, 8).Formula = "O/B"
            oSheet.Rows.Cells(mRow + 3, 9).Formula = "Issue"
            oSheet.Rows.Cells(mRow + 3, 10).Formula = "Balance"
            
            oSheet.Rows.Cells(mRow + 3, 3).Font.Underline = True
            oSheet.Rows.Cells(mRow + 3, 5).Font.Underline = True
            oSheet.Rows.Cells(mRow + 3, 8).Font.Underline = True
            oSheet.Rows.Cells(mRow + 3, 9).Font.Underline = True
            oSheet.Rows.Cells(mRow + 3, 10).Font.Underline = True
            
            Dim mSqlStr1 As String, mDate As String
            mSqlStr = ""
            mSqlStr = "select ChlnNumber as ChlnNumber,abs(Qty) as Qty,i.Name as Name,convert(varchar,Docdate,103) as Docdate,'' as b from stock inner join ItemMaster i on i.Code=stock.code where Branch='ho' and YearCode+type+stock.Prefix+Sno+Srl in ('" + mStr + "') order by Stock.TouchValue "
            mSqlStr1 = "select Abs(Qty) as Qty from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and Stock.prefix='" + gPrefix + "' and srl='" + gSrl + "'"
            
            Set mRs = Nothing
            mRs.Open mSqlStr, mConnData, adOpenStatic, adLockReadOnly
            mRs1.Open mSqlStr1, mConnData, adOpenStatic, adLockReadOnly
            
            mRow = mRow + 3
            Col = 0
            z = 0
            If mRs.EOF <> True Then
                For z = 0 To mRs.RecordCount - 1
                    For Col = 0 To mRs.Fields.Count - 1
                        If Col = 0 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mRs!ChlnNumber
                            oSheet.Rows.Cells(mRow + 1, 3).HorizontalAlignment = xlCenter
                        ElseIf Col = 1 Then
                            oSheet.Rows.Cells(mRow + 1, 5).Formula = mRs!Name
                        ElseIf Col = 2 Then
                            oSheet.Rows.Cells(mRow + 1, 8).Formula = mRs!Qty
                        ElseIf Col = 3 Then
                            oSheet.Rows.Cells(mRow + 1, 9).Formula = mRs1!Qty
                        ElseIf Col = 4 Then
                            oSheet.Rows.Cells(mRow + 1, 10).Formula = Val(mRs!Qty) - Val(mRs1!Qty)
                            mDate = mRs!Docdate
                        End If
                    Next
                    mRs.MoveNext
                    mRs1.MoveNext
                    mRow = mRow + 1
                Next
                
            End If
            oSheet.Range("B11:K50").Font.Size = 10.5
            
            
            mRow = mRow + 6
            oSheet.Rows.Cells(51, 2).Formula = " Place : Khatraj"
            oSheet.Rows.Cells(51, 9).Formula = "    Knack Packaging"
            oSheet.Rows.Cells(52, 2).Formula = " Date : " + mDate
            oSheet.Rows.Cells(54, 9).Formula = "Signature of the Processor"
            
            oSheet.Range("B51:B52").Font.Size = 11
            oSheet.Range("B51:B52").Font.Bold = True
            
            oSheet.Range("I51:I51").Font.Size = 14
            oSheet.Range("I51:I51").Font.Bold = True
            
            oSheet.Range("I54:I54").Font.Size = 11
            oSheet.Range("I54:I54").Font.Bold = True
            
            mRs.Close
            mRs1.Close
            
            oSheet.Range("B1:B55").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("B55:K55").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("K1:K55").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("B1:K1").Borders(xlTop).LineStyle = xlContinuous
            
            
            
            oSheet.PageSetup.Zoom = 90
            oSheet.PageSetup.Orientation = xlPortrait
            oSheet.PageSetup.PaperSize = xlPaperA4
            
            oSheet.Range("A1:A1000").ColumnWidth = 0.8
'            oSheet.Range("B12:B1000").ColumnWidth = 25.14
'            oSheet.Range("C12:C1000").ColumnWidth = 11.71
'            oSheet.Range("D12:D1000").ColumnWidth = 14.14
            oSheet.Range("E12:E1000").ColumnWidth = 9.43
            oSheet.Range("F12:F1000").ColumnWidth = 9.43
            oSheet.Range("G12:G1000").ColumnWidth = 9.43
            oSheet.Range("H12:H1000").ColumnWidth = 9.43
            oSheet.Range("I12:I1000").ColumnWidth = 9.43
            oSheet.Range("J12:J1000").ColumnWidth = 9.43
            oSheet.Range("K1:K1000").ColumnWidth = 5.14
            oSheet.Range("L1:L1000").ColumnWidth = 0.8
            OExcel.Visible = True
            Unload Me
End Sub

Private Sub Form_Load()
    gBranch = "Ho"
    gYearcode = "00101042013"
    gType = "ISU"
    gPrefix = Space(8)
    gSrl = "000001"
    
    Call Main
    nTfat = nTfat
    Server = "(Local)"
    'Server = "SERVER1"
    
    nTfat = "nKnack"
    mConnTfat.Open ("Provider=SQLOLEDB.1;Uid=SA;Data Source=" & Server & ";Initial Catalog=" & nTfat & "")
    Database = "Knack001"
    mConnData.Open ("Provider=SQLOLEDB.1;UID=SA;Data Source=" & Server & ";Initial Catalog=" & Database & " ")
    'mConnData.Close
    
End Sub

Public Function findvalue(ByVal xsqlstr As String)
    findvalue = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open xsqlstr, mConnData, adOpenStatic, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then findvalue = rs.Fields(0)
    rs.Close
End Function
