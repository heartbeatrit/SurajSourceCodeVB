Attribute VB_Name = "ReportModule"
Option Explicit
    Public RepLeftMargin  As Currency
    Dim printerwidthnotset  As Boolean, reptopmargin As Currency, mxcol As Integer
    Public gRepHeading1 As String, gRepHeading2 As String, gRepPerdHeading As String
    Public mGraphTable As String
    
    Dim mbodynarrheight As Integer, mx As Currency
    Public gSoftwareHeading As String
    
Public Sub SetGridReport(Grid As MSHFlexGrid, mRepQuery As String)
    mGraphTable = ""
    Dim mRepCode As String, rsRep As New ADODB.Recordset, mTempTable As String, mGraph As Boolean
    mRepCode = Grid.Tag
    rsRep.CursorLocation = adUseClient
    rsRep.Open "Select * from " + gDataBaseGen + ".dbo.TfatSearch where Code='" + mRepCode + "' order by Sno", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsRep.EOF = True Then
        MsgBox "Report Format Not Found", vbOKOnly + vbInformation
        rsRep.Close
        Exit Sub
    End If
    
    If mRepQuery = "" Then
        rsRep.Close
        MsgBox "Report Query Not Found", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    'mTempTable = TempFileNameGet()
    
    On Error GoTo mError
    
    cnnData.Execute "Select * into " + mTempTable + " from (" + mRepQuery + ") as a"
    
    Grid.Clear: Grid.Rows = 2: Grid.Cols = 2: Grid.FixedRows = 1: Grid.FixedCols = 1
    
    Dim rsData As New ADODB.Recordset, mStr As String, mNumField As String, mTotal As Boolean, mSubTotal As Boolean, mno As Integer
    mTotal = False: mSubTotal = False
    rsData.CursorLocation = adUseClient
    rsData.Open "Select * from " + gDataBaseGen + ".Dbo.TfatSearch where Code='" + mRepCode + "' order by Sno", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        rsData.MoveFirst
        If Trim(rsData!SubTotalon) <> "" Then mSubTotal = True
        rsData.MoveNext
        Do While rsData.EOF = False
            mno = mno + 1
            If UCase(rsData!ColType) = "STR" And rsData!CalculatedCol = False Then
                If Trim(rsData!ColCondition) <> "" Then
                    mStr = mStr + " (Case when " + rsData!ColCondition + " then " + rsData!ColField + " else '' end) as Col" + CStr(mno) + ","
                Else
                    mStr = mStr + " " + rsData!ColField + " as Col" + CStr(mno) + ","
                End If
            ElseIf UCase(rsData!ColType) = "NUM" And rsData!CalculatedCol = False Then
                If Trim(rsData!ColCondition) <> "" Then
                    mStr = mStr + " (Case when  " + rsData!ColCondition + " then Ltrim(Rtrim(Str(" + rsData!ColField + ",20," + CStr(rsData!Decs) + "))) else 0 end)  Col" + CStr(mno) + ","
                Else
                    mStr = mStr + "Ltrim(Rtrim(Str(" + rsData!ColField + ",20," + CStr(rsData!Decs) + "))) as Col" + CStr(mno) + ","
                End If
                If rsData!YesTotal = True Then mNumField = mNumField + "Sum(" + rsData!ColField + ") as [" + rsData!ColHead + "],"
                If mTotal = False And rsData!YesTotal = True Then mTotal = True
            ElseIf UCase(rsData!ColType) = "QTY" And rsData!CalculatedCol = False Then
                mStr = mStr + "Ltrim(Rtrim(Str(" + rsData!ColField + ",3))) as [" + rsData!ColHead + "],"
            ElseIf UCase(rsData!ColType) = "RTE" And rsData!CalculatedCol = False Then
                mStr = mStr + "Ltrim(Rtrim(Str(" + rsData!ColField + ",3)) as [" + rsData!ColHead + "],"
            ElseIf (UCase(rsData!ColType) = "DTE" Or UCase(rsData!ColType) = "DTM") And rsData!CalculatedCol = False Then
                If Trim(rsData!ColCondition) <> "" Then
                    mStr = mStr + "(Case when " + rsData!ColCondition + " then  Convert(Varchar(10)," + rsData!ColField + ",103) else '' end) as Col" + CStr(mno) + ","
                Else
                    mStr = mStr + "Convert(Varchar(10)," + rsData!ColField + ",103) as Col" + CStr(mno) + ","
                End If
            ElseIf rsData!CalculatedCol = True Then
                mStr = mStr + "'' as [" + rsData!ColHead + "],"
            End If
            If rsData!GraphCol = True Then mGraph = True
            rsData.MoveNext
        Loop
        rsData.MoveFirst
        If mStr <> "" Then mStr = Mid(mStr, 1, Len(mStr) - 1)
        mStr = "Select " + mStr + " from " + mTempTable
        If Trim(rsData!Sortedon) <> "" Then mStr = mStr + " order by " + rsData!Sortedon
    End If
    rsData.Close
    
    OpenRsView rsData, , , , mStr
    If rsData.EOF = False Then
        Set Grid.DataSource = rsData
            Grid.WordWrap = True
        If mGraph = True Then
            mGraphTable = mTempTable
        End If
    Else
        MsgBox "Data Not Found", vbOKOnly + vbInformation
        rsRep.Close
        Exit Sub
    End If
    rsData.Close
    
    'Group Head setting
    Dim mGroupHead  As Boolean, mCalculatedCol As Boolean
    mGroupHead = False
    If FindData(gDataBaseGenStr + "TfatSearch", "Code", "Code='" + mRepCode + "' and Ltrim(Rtrim(GroupHead))<>''") <> "" Then
        mGroupHead = True
    End If
    
    If mGroupHead = True Then
        Grid.FixedRows = 0
        Grid.AddItem "", 0
    End If
    
    mCalculatedCol = False
    rsRep.MoveFirst
    rsRep.MoveNext
    Do While rsRep.EOF = False
        If mGroupHead = True Then
            Grid.TextMatrix(0, rsRep!Sno) = rsRep!GroupHead
            Grid.TextMatrix(1, rsRep!Sno) = rsRep!ColHead
        Else
            Grid.TextMatrix(0, rsRep!Sno) = rsRep!ColHead
        End If
        If rsRep!IsHidden = True Then
            Grid.ColWidth(rsRep!Sno) = 0
        Else
            Grid.ColWidth(rsRep!Sno) = rsRep!ColWidth
        End If
        If rsRep!FormatString = "L" Then
            Grid.ColAlignment(rsRep!Sno) = 1
        ElseIf rsRep!FormatString = "R" Then
            Grid.ColAlignment(rsRep!Sno) = 7
        ElseIf rsRep!FormatString = "C" Then
            Grid.ColAlignment(rsRep!Sno) = 4
        End If
        
        'Fixed rows Center Alignment
        Dim i As Integer, n As Integer
        For i = 0 To Grid.Cols - 1
            For n = 0 To Grid.FixedRows - 1
                Grid.Row = n
                Grid.Col = i
                Grid.CellAlignment = 5
                Grid.WordWrap = True
                If mGroupHead = True Then
                    Grid.Row = 0
                    Grid.Col = i
                    Grid.CellAlignment = 5
                End If
            Next
        Next
        
        If mCalculatedCol = False And rsRep!CalculatedCol = True Then mCalculatedCol = True
        
        rsRep.MoveNext
    Loop
    
    If FindData(gDataBaseGenStr + "TfatSearch", "FitToHeight", "Code='" + mRepCode + "' And FitToHeight=1") = "True" Then
        Grid.FixedRows = 0
        Grid.RowHeightMin = 450
        Grid.RowHeight(0) = 250
        Grid.FixedRows = 1
    End If
    
    'Numeric Total
    
    If mSubTotal = True Then GridSubTotal Grid, mRepCode, rsRep
    
    If mSubTotal = False And mTotal = True And mNumField <> "" Then
        Dim mCol As Integer, mrow As Integer
        If mGroupHead = True Then mrow = 1 Else mrow = 0
        mNumField = Mid(mNumField, 1, Len(mNumField) - 1)
        mNumField = "Select " + mNumField + " from " + mTempTable
        OpenRsView rsData, , , , mNumField
        Dim ma As String
        ma = ""
        If rsData.EOF = False Then
            Grid.AddItem ""
            mrow = Grid.Rows - 1
            For i = 0 To Grid.Cols - 1
                For n = 0 To rsData.Fields.Count - 1
                    If UCase(rsData.Fields(n).Name) = UCase(Grid.TextMatrix(mCol, i)) Or UCase(rsData.Fields(n).Name) = UCase(Grid.TextMatrix(mCol + 1, i)) Then
                        If Grid.TextMatrix(Grid.Rows - 1, i - 1) <> "Grand Total : " And ma = "" Then
                            Grid.TextMatrix(Grid.Rows - 1, i - 1) = "Grand Total : "
                            ma = "OK"
                        End If
                        Grid.TextMatrix(Grid.Rows - 1, i) = Round(rsData.Fields(n).Value, 2)
                    End If
                    Grid.Row = Grid.Rows - 1: Grid.Col = i
                    Grid.CellBackColor = &HC0C0C0
                    Grid.CellFontBold = True
                Next
            Next
        End If
    End If
    
    If Grid.FixedCols <> 0 Then Grid.ColWidth(0) = 0
    
    If mGraphTable = "" Then cnnData.Execute "Drop Table " + mTempTable
    
    If mGroupHead = True Then
        Grid.MergeRow(0) = True
        Grid.FixedRows = 2
    End If
    
    If mCalculatedCol = True Then GridFunction Grid, mRepCode
  If Dir(App.Path + "\GOLF.INF") = "" Then
    If InStr(1, mRepCode, "Salary") <> 0 Then
        Grid.RowHeightMin = 1100
    End If
  Else
    If InStr(1, mRepCode, "Salary") <> 0 Then
        Grid.RowHeightMin = 700
    End If
  End If

mError:
    If Err.Number <> 0 Then MsgBox Err.Description
    'MsgBox Err.Description, vbOKOnly + vbInformation
End Sub

Public Sub GridSubTotal(Grid As MSHFlexGrid, mRepCode As String, rsRep As ADODB.Recordset)
    If rsRep.RecordCount = 0 Then
        Exit Sub
    End If
    
    If FindData(gDataBaseGen + ".Dbo.TfatSearch", "Code", "Code='" + mRepCode + "' and Ltrim(Rtrim(SubTotalon))<>''") <> mRepCode Then
        Exit Sub
    End If
    
    'SubTotal on Grid
    Dim mArrSub() As String, mArrSubCol() As String, mArrSubTotal() As Currency
    Dim mrow As Integer, i As Integer, X As Integer, Y As Integer, n As Integer, mStr As String
    Dim mTotal() As Currency, mSubTotal() As Currency, mTotalon As String
    ReDim Preserve mTotal(Grid.Cols)
    ReDim Preserve mSubTotal(Grid.Cols)
    
    rsRep.MoveFirst
    If Trim(rsRep!SubTotalon) <> "" Then
        mArrSubCol = Split(rsRep!SubTotalon, ",")
        ReDim Preserve mArrSub(UBound(mArrSubCol) + 1)
        ReDim Preserve mArrSubTotal(UBound(mArrSubCol) + 1)
        Do While rsRep.EOF = False
            If UCase(rsRep!ColType) = "NUM" And rsRep!YesTotal = True Then
                mTotalon = mTotalon + " ." + CStr(rsRep!Sno) + "."
            End If
            rsRep.MoveNext
        Loop
    End If
    Dim mTotRows As Integer, mx As Currency, my As Integer
    mTotRows = Grid.Rows - 1
    
    Y = Grid.FixedRows - 1
    'Y = Grid.FixedRows
    For mx = Grid.FixedRows To Grid.Rows - 1
        For my = 0 To Grid.Cols - 1
            If InStr(mTotalon, Trim(CStr(my))) <> 0 Then
                
                mSubTotal(my) = mSubTotal(my) + Val(Grid.TextMatrix(Y, my))
                mTotal(my) = mTotal(my) + Val(Grid.TextMatrix(Y, my))
            End If
        Next
        Y = Y + 1
        
        For X = 0 To UBound(mArrSubCol)
            If mArrSub(X) <> Grid.TextMatrix(Y, mArrSubCol(X)) Then
                mArrSub(X) = Grid.TextMatrix(Y, mArrSubCol(X))
                Grid.AddItem "", Y
                
                For my = 0 To Grid.Cols - 1
                    If InStr(mTotalon, "." + Trim(CStr(my)) + ".") <> 0 Then
                        If mSubTotal(my) <> 0 Then
                            Grid.TextMatrix(Y, my) = mSubTotal(my)
                            Grid.Row = Y: Grid.Col = my
                            'Grid.CellBackColor = &HC0FFC0
                            Grid.CellFontBold = True
                        End If
                    End If
                    Grid.Row = Y
                    Grid.Col = my
                    Grid.CellBackColor = &HFFC0C0
                Next
                
                Y = Y + 1
                
                mArrSubTotal(X) = 0
                mStr = ""
                For n = 0 To Grid.Cols
                    If n <> Grid.Cols Then
                        mStr = mStr + mArrSub(X) + vbTab
                    Else
                        mStr = mStr + mArrSub(X)
                    End If
                Next
                
                For my = 0 To UBound(mSubTotal)
                    mSubTotal(my) = 0
                Next
                
                Grid.AddItem mStr, Y
                For my = 0 To Grid.Cols - 1
                    Grid.Col = my: Grid.Row = Y
                    'Grid.CellBackColor = &HFFC0C0
                    Grid.CellFontBold = True
                Next
                Grid.MergeRow(Y) = True
                Y = Y + 1
            End If
        Next
        'For my = 0 To Grid.Cols - 1
        '    If InStr(mTotalon, Trim(CStr(my))) <> 0 Then
        '        mSubTotal(my) = mSubTotal(my) + Val(Grid.TextMatrix(y, my))
        '        mTotal(my) = mTotal(my) + Val(Grid.TextMatrix(y, my))
        '    End If
        'Next
    Next
    
    For my = 0 To Grid.Cols - 1
        If InStr(mTotalon, Trim(CStr(my))) <> 0 Then
            mSubTotal(my) = mSubTotal(my) + Val(Grid.TextMatrix(Y, my))
            mTotal(my) = mTotal(my) + Val(Grid.TextMatrix(Y, my))
        End If
    Next
    Dim ma As String
    ma = ""
    If Y = Grid.Rows - 1 Then
        Grid.AddItem ""
        Grid.AddItem ""
        Y = Grid.Rows - 2
        For my = 0 To Grid.Cols - 1
            Grid.Row = Y: Grid.Col = my
            Grid.CellBackColor = &HFFC0C0
            Grid.CellFontBold = True
            If InStr(mTotalon, "." + Trim(CStr(my)) + ".") <> 0 Then
                'If my <> 0 Then
                If Grid.TextMatrix(Y + 1, my) <> "Grand Total :" And ma = "" Then
                    Grid.Row = Y + 1: Grid.Col = my - 1
                    Grid.CellBackColor = &HC0C0C0
                    Grid.CellFontBold = True
                    Grid.TextMatrix(Y + 1, my - 1) = "Grand Total :"
                    ma = "ok"
                End If
                    Grid.TextMatrix(Y, my) = mSubTotal(my)
                    'Grid.Row = Y: Grid.Col = my
                    'Grid.CellBackColor = &HC0FFC0
                    'Grid.CellFontBold = True
                    Grid.TextMatrix(Y + 1, my) = mTotal(my)
                    Grid.Row = Y + 1: Grid.Col = my
                    Grid.CellBackColor = &HC0C0C0
                    Grid.CellFontBold = True
                'End If
            End If
        Next
    End If
    If Grid.FixedCols <> 0 Then Grid.FixedCols = 0: Grid.ColWidth(0) = 0
End Sub

Public Sub GridHeading(Grid As MSHFlexGrid)
    Dim mRepCode As String, rsRep As New ADODB.Recordset, mTempTable As String
    mRepCode = Grid.Tag
    rsRep.CursorLocation = adUseClient
    rsRep.Open "Select * from " + gDataBaseGen + ".dbo.TfatSearch where Code='" + mRepCode + "' order by Sno", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsRep.EOF = True Then
        MsgBox "Report Format Not Found", vbOKOnly + vbInformation
        rsRep.Close
        Exit Sub
    End If
    
    Dim mRepQuery As String
    mRepQuery = FindData(gDataBaseGen + ".Dbo.MyownReports", "UserQuery", "Code='" + mRepCode + "'")
    If mRepQuery = "" Then
        rsRep.Close
        MsgBox "Report Query Not Found", vbOKOnly + vbInformation
        Exit Sub
    End If
    Grid.Clear: Grid.Rows = 2:  Grid.FixedRows = 1: Grid.FixedCols = 1
    Grid.Cols = rsRep.RecordCount
    'Group Head setting
    Dim i As Integer, n As Integer, mGroupHead  As Boolean
    mGroupHead = False
    rsRep.MoveFirst
    rsRep.Find ("Sno=0")
    If rsRep.EOF = False Then
        For i = 0 To rsRep.Fields.Count - 1
            If Trim(rsRep!GroupHead) <> "" Then
                mGroupHead = True
                Exit For
            End If
        Next
    End If
    If mGroupHead = True Then
        Grid.AddItem "", 0
        Grid.FixedRows = 2
    End If
    rsRep.MoveFirst
    rsRep.MoveNext
    Do While rsRep.EOF = False
        If mGroupHead = True Then
            Grid.TextMatrix(0, rsRep!Sno) = rsRep!GroupHead
            Grid.TextMatrix(1, rsRep!Sno) = rsRep!ColHead
        Else
            Grid.TextMatrix(0, rsRep!Sno) = rsRep!ColHead
        End If
        If rsRep!IsHidden = True Then
            Grid.ColWidth(rsRep!Sno) = 0
        Else
            Grid.ColWidth(rsRep!Sno) = rsRep!ColWidth
        End If
        rsRep.MoveNext
    Loop
    If Grid.Rows = 1 Then Grid.Rows = 1
    If Grid.FixedRows = 0 Then Grid.FixedRows = 1
End Sub

Private Sub GridFunction(Grid As MSHFlexGrid, mRepCode As String)
    Dim mrow As Currency
    Dim rsRep As New ADODB.Recordset
    OpenRsView rsRep, gDataBaseGenStr + "TfatSearch", "Code='" + mRepCode + "' And CalculatedCol=1", "ColField,Sno,ColType,Decs", , "Sno"
    If rsRep.RecordCount = 0 Then
        rsRep.Close
        Exit Sub
    End If
    
    Dim i As Integer, X As Integer
    
    For i = Grid.FixedRows To Grid.Rows - 1
        mrow = mrow + 1
        For X = Grid.FixedCols To Grid.Cols - 1
            rsRep.MoveFirst
            rsRep.Find "Sno=" + CStr(X)
            If rsRep.EOF = False Then
                If InStr(UCase(rsRep!ColField), "~LINENO") <> 0 Then
                    Grid.TextMatrix(i, X) = CStr(mrow)
                End If
            End If
        Next
    Next
    rsRep.Close
End Sub

Public Sub GridLineSelectColor(Grid As MSHFlexGrid)

End Sub

'XXXXXXXXXXXXXXXXXXXX Printing Part of Grid Start From Here
Public Function GridPrint(Grid As MSHFlexGrid)
    Dim mcurrentx As Currency, mcurrenty As Currency, mCellWidth As Integer
    Dim mTColWidth As Integer, mRowHeigh As Integer, mGridWidth As Integer
    Dim mColWidth As Integer, mScaleHeight As Integer, mScaleWidth As Integer
    Dim mrow As Integer, mxRow As Integer, myRow As Integer, mCol As Integer
    Dim LeftMargin As Integer, mtext As String, mTextLast As String, mPageNo As Integer
    Dim mRepCode As String, mFooter As String
    
    mRepCode = Grid.Tag
    mPageNo = 0
    RepLeftMargin = 250
    mScaleHeight = Printer.ScaleHeight
    mScaleWidth = Printer.ScaleWidth
    LeftMargin = RepLeftMargin
    mcurrentx = LeftMargin
    mCol = 0
    mTColWidth = 0
    Printer.Orientation = 1
    
    mFooter = FindData(gDataBaseGenStr + "TfatSearch", "SubCodeOf+' --> '+Code", "Code='" + mRepCode + "' And Ltrim(Rtrim(SubCodeOf))<>''")
    
    Do While mCol <> Grid.Cols
        If Grid.ColWidth(mCol) > 0 Then mTColWidth = mTColWidth + Grid.ColWidth(mCol)
        mCol = mCol + 1
    Loop
    
    printerwidthnotset = False
    
    If mTColWidth > mScaleWidth Then
       MsgBox "Print Width Not Proper. Please Resize Some Column.", vbOKOnly + vbInformation
       printerwidthnotset = True
       Exit Function
    End If
    
    Call GridPrintHeadingNoDatabase(mPageNo, Grid, mTColWidth, mScaleWidth)
    
    'Report Heading - Fixed row Print
    mcurrentx = RepLeftMargin
    mrow = 0
    mcurrenty = reptopmargin
    mcurrenty = 1300 + reptopmargin
    Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
    mrow = 0
    mcurrentx = LeftMargin
    Do While mrow <> Grid.FixedRows
        mCol = 0
        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mrow))
        Do While mCol <> Grid.Cols
            If Grid.ColWidth(mCol) <> 0 Then
                Grid.Row = mrow
                Grid.Col = mCol
                mtext = Grid.TextMatrix(mrow, mCol)
                mColWidth = IIf(Grid.ColWidth(mCol) < 0, 1000, Grid.ColWidth(mCol))
                Printer.Font = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize
                Printer.FontItalic = Grid.CellFontItalic
                Printer.FontBold = True
                Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mrow) - Printer.TextHeight(Trim(mtext))) / 2)
                Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
                Printer.Print mtext
                mcurrentx = mcurrentx + IIf(Grid.ColWidth(mCol) < 0, 1000, Grid.ColWidth(mCol))
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mrow))
'            Else
'                Grid.Row = mrow
'                Grid.Col = mCol
'                mtext = Grid.TextMatrix(mrow, mCol)
'                mColWidth = IIf(Grid.ColWidth(mCol) < 0, 1000, Grid.ColWidth(mCol))
'                Printer.Font = Grid.CellFontName
'                Printer.FontSize = Grid.CellFontSize
'                Printer.FontItalic = Grid.CellFontItalic
'                Printer.FontBold = True
'                Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mrow) - Printer.TextHeight(Trim(mtext))) / 2)
'                Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
'                Printer.Print mtext
'                mcurrentx = mcurrentx + IIf(Grid.ColWidth(mCol) < 0, 1000, Grid.ColWidth(mCol))
'                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mrow))
            
'            ElseIf mCol = 4 Or mCol = 11 Then
'                If frmStockVal.Opt1Above.Value = True And mCol = 11 Then
'
'                Else
'                    Grid.Row = mrow
'                    Grid.Col = mCol
'                    mtext = Grid.TextMatrix(mrow, mCol)
'                    mColWidth = 1000
'                    Printer.Font = Grid.CellFontName
'                    Printer.FontSize = Grid.CellFontSize
'                    Printer.FontItalic = Grid.CellFontItalic
'                    Printer.FontBold = True
'                    Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mrow) - Printer.TextHeight(Trim(mtext))) / 2)
'                    Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
'                    Printer.Print mtext
'                    mcurrentx = mcurrentx + 1000
'                    Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mrow))
'                End If
            End If
            mCol = mCol + 1
        Loop
        mcurrentx = LeftMargin
        mcurrenty = mcurrenty + Grid.RowHeight(mrow)
        Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
        mrow = mrow + 1
    Loop
    
    'Report Body Print
    mrow = Grid.FixedRows
    Dim i As Integer, n As Integer, mMergeRowPrint As Boolean, mOldText As String
    For i = Grid.FixedRows To Grid.Rows - 1
        mCol = 0
        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mrow))
        mMergeRowPrint = False
        mOldText = ""
        For n = Grid.FixedCols To Grid.Cols - 1
                Grid.Col = n
                Grid.Row = i
'                If n = 4 Or n = 11 Then
'                    If frmStockVal.Opt1Above.Value = True And n = 11 Then
'                        Grid.ColWidth(n) = 0
'                    Else
'                        Grid.ColWidth(n) = 1000
'                    End If
'                End If
            If Grid.ColWidth(n) <> 0 Then
                mtext = Grid.TextMatrix(i, n)
                mColWidth = IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n))
                Grid.Col = n
                Grid.Row = i
                Printer.Font = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize
                Printer.FontBold = Grid.CellFontBold
                Printer.FontItalic = Grid.CellFontItalic
                Printer.CurrentX = mcurrentx + 50
                If Grid.RowHeight(i) > 350 Then
                   Printer.CurrentY = mcurrenty
                Else
                   Printer.CurrentY = mcurrenty + ((Grid.RowHeight(i) - Printer.TextHeight(Trim(mtext))) / 2)
                End If
                If n = 13 Then
                    If Grid.ColAlignment(n) >= 7 And Grid.ColAlignment(n) <= 9 Then
                       Printer.CurrentX = mcurrentx + mColWidth - Printer.TextWidth(mtext) - 50
                    End If
                End If
                If Grid.MergeCol(n) = True Then
                    If Grid.TextMatrix(i - 1, n) <> mtext Then
                        Printer.Print mtext
                    End If
                ElseIf Grid.MergeRow(i) = True Then
                    'Changed on 10-02-2011
                    'If mMergeRowPrint = False Then
                    '    Printer.Print mtext
                    '    mMergeRowPrint = True
                    'End If
                    If mtext = mOldText Then
                        mtext = ""
                    Else
                        Printer.Print "                      " + mtext
                        mOldText = mtext
                    End If
                Else
                    If Printer.TextWidth(mtext) > IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)) Then
                        If FindData(gDataBaseGenStr + "TfatSearch", "FitToHeight", "Code='" + mRepCode + "' And Sno='" + CStr(n) + "'") = "True" Then
                            Printer.CurrentY = mcurrenty
                            Call GridPrintRowHeight(mrow, mCol, mtext, IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)), Printer.CurrentX, Printer.CurrentY)
                        Else
                                Printer.Print mtext
                        End If
                    Else
                                Printer.Print mtext
                    End If
                End If
                
                
                Printer.Line (mcurrentx, mcurrenty + Grid.RowHeight(i))-(mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)), mcurrenty + Grid.RowHeight(i))
                If Grid.MergeRow(i) = True Then
                    If n = Grid.Cols - 1 Then
                        Printer.Line (mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)), mcurrenty)-(mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)), mcurrenty + Grid.RowHeight(i))
                    End If
                Else
                    Printer.Line (mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)), mcurrenty)-(mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)), mcurrenty + Grid.RowHeight(i))
                End If
                
                mcurrentx = mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n))
                'mTextLast = Grid.TextMatrix(mRow, mCol)
            End If
            ''''jjmCol = mCol + 1
        Next
        mMergeRowPrint = False
        mcurrentx = LeftMargin
        mcurrenty = mcurrenty + Grid.RowHeight(i)
        
        
        '''jjjmRow = mRow + 1
        If mcurrenty >= (mScaleHeight - 1000) And i <> Grid.Rows Then
                       
            Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
            Printer.CurrentY = mScaleHeight - 250
            Printer.CurrentX = RepLeftMargin
            Printer.FontBold = True
            Printer.FontSize = 6
            Printer.FontName = "Verdana"
           ' Printer.Print "T.fat                    " + mFooter
            
            Printer.CurrentY = mScaleHeight - 250
            Printer.CurrentX = RepLeftMargin + 800
            Printer.FontSize = 6
            Printer.FontName = "Verdana"
            'Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
            
            Printer.NewPage
            ''Call gridprintheading(rsrep, mpageno, grid)
            Call GridPrintHeadingNoDatabase(mPageNo, Grid, mTColWidth, mScaleWidth)
            mcurrentx = LeftMargin
            mcurrenty = 1300
            Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
            mcurrentx = LeftMargin
            mxRow = 0
            mxcol = 0
            Do While mxRow <> Grid.FixedRows
                mxcol = 0
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mrow))
                Do While mxcol <> Grid.Cols
                    If Grid.ColWidth(mxcol) <> 0 Then
                        Grid.Col = mxcol
                        Grid.Row = mxRow
                        mtext = Grid.TextMatrix(mxRow, mxcol)
                        mColWidth = IIf(Grid.ColWidth(mxcol) < 0, 1000, Grid.ColWidth(mxcol))
                        Printer.Font = Grid.CellFontName
                        Printer.FontSize = Grid.CellFontSize
                        Printer.FontItalic = Grid.CellFontItalic
                        Printer.FontBold = True
                        Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mxRow) - Printer.TextHeight(Trim(mtext))) / 2)
                        Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
                        Printer.Print mtext
                        mcurrentx = mcurrentx + IIf(Grid.ColWidth(mxcol) < 0, 1000, Grid.ColWidth(mxcol))
                        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mxRow))
                    End If
                    mxcol = mxcol + 1
                Loop
              '  Printer.Zoom = 60
                mcurrentx = LeftMargin
                mcurrenty = mcurrenty + Grid.RowHeight(mxRow)
                Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
                mxRow = mxRow + 1
            Loop
        End If
    Next
            
            
  If Dir(App.Path + "\GOLF.Inf") = "" Then
    If InStr(1, mRepCode, "Salary") <> 0 Or InStr(1, mRepCode, "Bonus") <> 0 Then
        Printer.CurrentY = mScaleHeight - 750
        Printer.CurrentX = RepLeftMargin
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "  ___________"
                
        Printer.CurrentY = mScaleHeight - 750
        Printer.CurrentX = RepLeftMargin + 4500
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "___________"
        
        Printer.CurrentY = mScaleHeight - 750
        Printer.CurrentX = RepLeftMargin + 9000
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "___________"
        
        
        Printer.CurrentY = mScaleHeight - 750
        Printer.CurrentX = RepLeftMargin + 13500
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "___________"
        
        '2
        Printer.CurrentY = mScaleHeight - 500
        Printer.CurrentX = RepLeftMargin
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print ""
                
        Printer.CurrentY = mScaleHeight - 500
        Printer.CurrentX = RepLeftMargin + 4500
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "Bipin Prajapati"
        
        Printer.CurrentY = mScaleHeight - 500
        Printer.CurrentX = RepLeftMargin + 9000
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "Shilpa Patel"
        
        
'        Printer.CurrentY = mScaleHeight - 500
'        Printer.CurrentX = RepLeftMargin + 13500
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "Kunal Shah"
        
        
        '3
        Printer.CurrentY = mScaleHeight - 300
        Printer.CurrentX = RepLeftMargin
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "Dy. Manager"
                
        Printer.CurrentY = mScaleHeight - 300
        Printer.CurrentX = RepLeftMargin + 4500
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "Sr. Manager"
        
        Printer.CurrentY = mScaleHeight - 300
        Printer.CurrentX = RepLeftMargin + 9000
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "  Director(Comm.)"
        
        
'        Printer.CurrentY = mScaleHeight - 300
'        Printer.CurrentX = RepLeftMargin + 13500
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "MD & CEO"
        
    'Over
   Else
    
  End If
 End If
    Printer.CurrentY = mScaleHeight - 150
    Printer.CurrentX = RepLeftMargin
    Printer.FontBold = True
    Printer.FontSize = 6
    Printer.FontName = "Verdana"
    
    'Printer.Print "T.fat                    " + mFooter
    
    Printer.CurrentY = mScaleHeight - 150
    Printer.CurrentX = RepLeftMargin + 800
    Printer.FontSize = 6
    Printer.FontName = "Verdana"
    'Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
    'Printer.Print "Email Generate From T.fat ERP"
    'Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
    Printer.EndDoc
End Function

Public Function GridPrintHeadingNoDatabase(mPageNo As Integer, gridrep As MSHFlexGrid, mTColWidth As Integer, mScaleWidth As Integer)
    Dim xleftmargin As Integer
    Dim xtopmargin As Integer
    Dim my As Integer
    Dim mx As Integer
    'gRepHeading1 = FindData(gDataBaseGenStr + "TfatSearch", "FormatString", "Code='" + gridrep.Tag + "' And Sno=0")
    
    If UCase(frmStockVal.Caption) = "TFATDEMO" Then
        gRepHeading1 = "SURAJ ENTERPRISE PVT LTD"
    ElseIf UCase(frmStockVal.Caption) = "TFATDSPL001" Then
        gRepHeading1 = "DINESH STAINLESS PVT LTD"
    ElseIf UCase(frmStockVal.Caption) = "TFATNMJ001" Then
        gRepHeading1 = "NISHA MAHESH JAIN"
    ElseIf UCase(frmStockVal.Caption) = "TFATSIPL001" Then
        gRepHeading1 = "SURAJ IMPEX PVT LTD"
    ElseIf UCase(frmStockVal.Caption) = "TFATSILLP" Then
        gRepHeading1 = "SURAJ IMPEX LLP"
    ElseIf UCase(frmStockVal.Caption) = "TFATSSPL1" Then
        gRepHeading1 = "SURAJ STEELMET PVT. LTD."
    Else
        gRepHeading1 = ""
    End If
    If gRepHeading1 = "" Then
        Dim msql As String
            msql = ReadFile1(App.Path + "\COMPANYNAME.txt")
 
        gRepHeading1 = msql
    End If
    'If FindData(gDataBaseGenStr + "TfatSearch", "CalculatedCol", "Code='" + gridrep.Tag + "' And Sno=0") = 1 Then
    '    gRepHeading2 = ""
    'Else
    '    gRepHeading2 = Replace(gRepHeading2, "'", "")
    'End If
    RepLeftMargin = 250
    reptopmargin = 0
    mPageNo = mPageNo + 1
    mx = RepLeftMargin
    my = 200
    
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.FontName = "Tahoma"
    Printer.FontBold = True
    Printer.FontSize = 10
    Printer.FontBold = True
    my = my + 200
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.CurrentX = RepLeftMargin
    my = my + 200
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print gRepHeading1 + "                                        Page No. " + Trim(Str(mPageNo)) + "      Run Date " + Format(findvalue("Select getdate()"), "dd-mm-yyyy hh:mm")
    Printer.FontBold = False
    Printer.FontSize = 9
    'Printer.CurrentX = RepLeftMargin + (mScaleWidth / 2)
    
    'Printer.CurrentY = my
    'Printer.FontSize = 10
    'Printer.Print
    gRepHeading2 = "Stock Valuation using Method : FIFO"
    Dim mRepstr1 As String
    mRepstr1 = "PERIOD : As On " + Format(frmStockVal.EndDate.Value, "DD/MM/YYYY")
    my = my + 200
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print gRepHeading2
    Printer.FontBold = True
    my = my + 200
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print mRepstr1
    Printer.FontBold = True
    my = my + 200
    Printer.CurrentY = my
    'Printer.FontBold = False
End Function

Public Function FitInHeight(mRepCode As String, Grid As MSHFlexGrid)
    Dim i As Integer, n As Integer
    Dim rsReport As New ADODB.Recordset
    Dim rsData As New ADODB.Recordset
    Dim mCol As Integer
    Dim mheading As Integer
    Dim msqlstr1 As String
    Dim mdataval As String
    Grid.Visible = True
    i = 2
    mCol = 0
    'rsReport.CursorLocation = adUseClient
   ' rsReport.Open "Select * from " + gDataBaseGen + ".Dbo.TfatSearch  where Code='" + mRepCode + "' order by Sno", cnndata, adOpenStatic, adLockReadOnly, adCmdText
    i = 1
    For i = Grid.FixedRows To Grid.Rows - 1
     '   rsReport.MoveFirst
        mCol = 0
      '  Do While Not rsReport.EOF
            mCol = mCol + 1
            Grid.Col = mCol
            Grid.Row = i
            If rsReport.Fields("FitToHeight") = True Then
                Dim mtext As String
                Dim mWidth As Integer
                mbodynarrheight = 0
                mWidth = Grid.ColWidth(mCol)
                mtext = Grid.TextMatrix(i, mCol)
                Grid.Row = i
                Grid.Col = mCol
                Printer.FontName = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize + 1
                If Printer.TextWidth(mtext) > mWidth And InStr(1, mtext, " ") > 0 Then
                    Dim mStr As String
                    Dim mstr1 As String
                    Dim mline As String
                    Dim mPos As Integer
                    Dim mx1 As Integer
                    Dim mLen As Integer
                    mStr = mtext
                    mLen = Len(mtext)
                    mline = ""
                    Do While mLen <> 0
                        mPos = InStr(1, mStr, " ")
                        mx1 = InStr(1, mStr, Chr(10))
                        If mx1 <> 0 And mx1 < mPos Then mbodynarrheight = mbodynarrheight + 250
                        If mPos <> 0 Then
                            mstr1 = Mid(mStr, 1, mPos)
                            If mPos = Len(mStr) Then
                                mStr = ""
                                mLen = 0
                            End If
                        Else
                            mPos = Len(mStr)
                            mstr1 = Mid(mStr, 1, mPos)
                            mLen = 0
                        End If
                        If mx1 = 0 And mPos = 0 Then mLen = 0
                        If mbodynarrheight > 32000 Then Exit Do
                        If (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mWidth Then
                            Printer.CurrentX = mx
                            mbodynarrheight = mbodynarrheight + 250
                            mline = ""
                        End If
                        mline = mline + mstr1
                        If (mLen - Len(mstr1)) <> 0 Then
                            mStr = Mid(mStr, mPos + 1, Len(mStr))
                        End If
                        If mLen = 0 Then
                            Printer.CurrentX = mx
                            mbodynarrheight = mbodynarrheight + 250
                        End If
                    Loop
                    Grid.Row = i
                    Grid.Col = mCol
                    If Grid.MergeCol(mCol) = False Then
                        If Grid.RowHeight(i) < mbodynarrheight Then Grid.RowHeight(i) = mbodynarrheight
                    Else
                        If Grid.TextMatrix(i - 1, mCol) <> Grid.TextMatrix(i, mCol) Then
                            If Grid.RowHeight(i) < mbodynarrheight Then Grid.RowHeight(i) = mbodynarrheight
                        End If
                    End If
                End If
            End If
            
      '      rsReport.MoveNext
      '  Loop
     '   mCol = 0
      '  rsReport.MoveFirst
    Next
    'rsReport.Close
    Grid.Visible = True
End Function

Public Function GridPrintRowHeight(mrow As Integer, mCol As Integer, mtext As String, mWidth As Integer, mcurx As Integer, mcury As Integer)
       If Printer.TextWidth(mtext) > mWidth Then
          Dim mStr As String
          Dim mstr1 As String
          Dim mline As String
          Dim mPos As Integer
          Dim mx1 As Integer
          Dim mfindmx1 As Boolean
          Dim mLen As Integer
          mbodynarrheight = 0
          mStr = mtext
          mLen = Len(mtext)
          mline = ""
          mfindmx1 = False
          Do While mLen <> 0
             mPos = InStr(1, mStr, " ")
             mx1 = InStr(1, mStr, Chr(10))
             If mx1 <> 0 And mx1 < mPos Then
                mstr1 = Mid(mStr, 1, mx1 - 2)
                mPos = mx1
                mfindmx1 = True
             Else
                mfindmx1 = False
                If mPos <> 0 Then
                   mstr1 = Mid(mStr, 1, mPos)
                   If mPos = Len(mStr) Then
                      mStr = ""
                      mLen = 0
                   End If
                Else
                   mPos = Len(mStr)
                   mstr1 = Mid(mStr, 1, Len(mStr))
                   mStr = ""
                   mLen = 0
                End If
             End If
             If mPos = 0 Then mLen = 0
             If mfindmx1 = True Then
                mline = mline + mstr1
                Printer.CurrentX = mcurx
                mbodynarrheight = mbodynarrheight + 250
                mline = ""
                mstr1 = ""
             ElseIf (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mWidth Then
                Printer.CurrentX = mcurx
                Printer.Print mline
                mbodynarrheight = mbodynarrheight + 260
                mline = ""
             End If
             mline = mline + mstr1
             If (mLen - Len(mstr1)) <> 0 Then
                mStr = Mid(mStr, mPos + 1, Len(mStr))
             End If
             If mLen = 0 Then
                Printer.CurrentX = mcurx
                Printer.Print mline
                mbodynarrheight = mbodynarrheight + 260
             End If
          Loop
       End If
End Function
Public Function FindData(mTable As String, mField As String, Optional mCond As String = "", Optional mDataType As String = "T", Optional msqlstr As String = "", Optional mTSGeneral As Boolean = False)
    If mDataType = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mTable = "TSGeneral.Dbo." + mTable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(msqlstr <> "", msqlstr, "Select " + mField + " from " + mTable + IIf(mCond <> "", " Where " + mCond, "")), cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
End Function

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal msqlstr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mgroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(msqlstr) <> "", msqlstr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mgroup <> "", " Group By " + mgroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), cnnData, adOpenStatic, adLockReadOnly, adCmdText
End Function
Public Function ReadFile1(ByVal xFile As String) As String
    If Dir(xFile, vbHidden) = "" Then Exit Function
    ReadFile1 = ""
    Dim MyChar
    MyChar = ""
    On Error Resume Next ' Ignore errors temporarily
    Open xFile For Input As #1  ' Try to open the file.
    If Err <> 0 Then
        ' File is already open or another error occurred.
        ' You can handle this situation here, such as closing the file if necessary.
        Close #1 ' Close the file, if it's open.
    Else
        ' No error, the file is open now.
        On Error GoTo 0 ' Reset error handling
        Do While Not EOF(1)   ' Loop until end of file.
            MyChar = Input(1, #1)   ' Get one character.
            ReadFile1 = ReadFile1 + MyChar
        Loop
        Close #1   ' Close the file.
    End If
End Function
