Attribute VB_Name = "MainProcOwnHRD"
  Option Explicit
'Option Explicit
Dim iLoop ' For Lacs
    
    Public XStd As New NatClsStd
    Public Xmain As New NatClsMain
    Public xPrint As New NatClsPrint
    Public gUser As String
''    Public xGateStd As New NatGateClsStd
''    Public xGateMain As New NatGateClsMain
    Private Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
    
    ' Nature connection
    Public gsNature As Boolean
    Public gsDBNature As ADODB.Connection
    Public gsDataNature As String
    '
    Public gsLocation As String
    Public gsBasic As Boolean
    Public gsHoliday1 As Byte
    Public gsHoliday2 As Byte
    Public gsBalance As Boolean
    Public gsPrintZero As Boolean
    Public gsTimeDec As Byte    ' new variable for no of dec of hours
    Public gsHrsPerDay As Byte  ' new variable for no of Hrs/day
    Public gsRemDays As Integer
    Public Const gConStr = """" ' to replace single quotes in strings-samuel
    Public gDataBase As String, gDataBaseGen As String, gDataBaseGenStr As String, gNature001 As String, gnTfatSet As String

Private Sub Main()
    If App.PrevInstance = True Then
        MsgBox App.ProductName + " is already active..", vbInformation + vbOKOnly
        End
        Exit Sub
    End If
    Xmain.gsModule = "H"
    Xmain.gsMainPath = App.Path
    If Right(Xmain.gsMainPath, 1) <> "\" Then Xmain.gsMainPath = Xmain.gsMainPath + "\"
    Xmain.gsAppPath = App.Path
    If Right(Xmain.gsAppPath, 1) = "\" Then Xmain.gsAppPath = XStd.CutRightString(Xmain.gsAppPath, 1)
    '
    If Dir(App.Path + "\TFATInstall.Inf") = "" Then
        Open App.Path + "\TFATInstall.Inf" For Output Access Write As #1
        Print #1, "TFATERP"
        Close #1
    End If
    '
    App.HelpFile = App.Path + "\NatureGuide.chm"
    'If Not Xmain.MainSetting("H") Then Exit Sub
    '''jjjSet XStd.tfatmain = tfatHRD
    Set XStd.xm = Xmain
    Set xPrint.xm = Xmain
    Set xPrint.XS = XStd
'    Set XStd.frmOptions = frmOptions
    '''jjjXmain.CheckCommandLine Command()
    xMainFillForFinance
    If Xmain.gsUserId <> "" Then    ' command parameters found
        '''jjjXStd.DataBaseOpen
        '''jjjIf Xmain.gsCurComp <> "" Then Xmain.gsCompanyName = IIf(Xmain.gsDemo, "Demo Company", XStd.GetCompanyName(Xmain.gsCurComp))
        '''jjjIf Xmain.gsCurBranch <> "" Then XStd.SelectBranchPara Xmain.gsCurBranch         ' set branch parameters
        '''jjjIf Xmain.gsUserId <> "" Then Xmain.GetUserData Xmain.gsUserId
        '''jjjIf Xmain.gsPeriod <> "" Then XStd.SelectPeriod Xmain.gsPeriod
    End If
    If Trim(Xmain.gsUserId) = "" Or Trim(Xmain.gsCurComp) = "" Then
        '''jjjUnload tfatHRD
        '''jjjSet tfatHRD = Nothing
    Else
        '''jjjXStd.SetTfatMain Xmain.gsUserId
    End If
    'FrmDashBoard.Show
    'FrmMain.Show
    FrmPassWord.Show
    'FrmTimer.Show
    'FrmPayment.Show
    'FrmReceipt.Show
    'FrmMonthly.Show
    'FrmSalaryUpdate.Show
   ' FrmContractor.Show
End Sub

' Compacts and encrypts database.
'*
'Public Sub CompactDB()
'    ' refrences : Microsoft 3.6 DAO Object Library.
'    On Error GoTo mError
'    Err.Number = 0
'    Screen.MousePointer = vbHourglass
'    XStd.WaitProcess True, "Compacting Databases.."
'    Screen.MousePointer = vbHourglass
'    Err.Clear   ' Clear all earlier errors
'    ' Before compacting database delete all temporary tables.
'    Dim tdf As New ADODB.Recordset
'    Set tdf = Xmain.gsDbDbf.OpenSchema(adSchemaTables)
'    Do While Not tdf.EOF
'        If UCase(Left(tdf!Table_Name, 3)) = "TMP" Then
'            On Error Resume Next
'            Xmain.gsDbDbf.Execute "DROP TABLE " & tdf!Table_Name
'            On Error GoTo 0
'        End If
'        tdf.MoveNext
'    Loop
'    tdf.Close
'    Set tdf = Nothing
'    '
'    If Xmain.gsDbDbf.State = adStateOpen Then Xmain.gsDbDbf.Close
'    If Xmain.gsnTfat.State = adStateOpen Then Xmain.gsnTfat.Close
'    If Xmain.gsdbSet.State = adStateOpen Then Xmain.gsdbSet.Close
'    '
'    Dim strSource As String, strDest As String
'    ' NatSetup.mdb
'    strSource = mId(Xmain.gsDataSet, 2, Len(Xmain.gsDataSet) - 2) & ".mdb"
'    strDest = mId(Xmain.gsDataSet, 2, Len(Xmain.gsDataSet) - 2) & ".cpt"
'    CompactTheDatabase strSource, strDest, False
'
'    ' nTfatset.mdb
'    strSource = mId(Xmain.gsDataStd, 2, Len(Xmain.gsDataStd) - 2) & ".mdb"
'    strDest = mId(Xmain.gsDataStd, 2, Len(Xmain.gsDataStd) - 2) & ".cpt"
'    CompactTheDatabase strSource, strDest, True
'
'    ' dbData.mdb
'    strSource = mId(Xmain.gsDataDbf, 2, Len(Xmain.gsDataDbf) - 2) & ".mdb"
'    strDest = mId(Xmain.gsDataDbf, 2, Len(Xmain.gsDataDbf) - 2) & ".cpt"
'    CompactTheDatabase strSource, strDest, True
'
'mError:
'    ' open the connections to the database.
'    ' NatSetup.mdb
'    If Xmain.gsdbSet.State = adStateOpen Then Xmain.gsdbSet.Close
'    Xmain.gsdbSet.CursorLocation = adUseClient
'    Xmain.gsConStrSet = "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source =" & mId(Xmain.gsDataSet, 2, Len(Xmain.gsDataSet) - 2) & ".mdb;"
'    Xmain.gsdbSet.ConnectionString = Xmain.gsConStrSet
'    Xmain.gsdbSet.CommandTimeout = 0
'    Xmain.gsdbSet.ConnectionTimeout = 0
'    Xmain.gsdbSet.Open
'
'    ' nTfatSet.mdb
'    If Xmain.gsnTfat.State = adStateOpen Then Xmain.gsnTfat.Close
'    Xmain.gsnTfat.CursorLocation = adUseClient
'    Xmain.gsConStrStd = "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source =" & mId(Xmain.gsDataStd, 2, Len(Xmain.gsDataStd) - 2) & ".mdb;Jet OLEDB:Database Password=Uma;"
'    Xmain.gsnTfat.ConnectionString = Xmain.gsConStrStd
'    Xmain.gsnTfat.CommandTimeout = 0
'    Xmain.gsnTfat.ConnectionTimeout = 0
'    Xmain.gsnTfat.Open
'
'    ' dbData.mdb
'    If Xmain.gsDbDbf.State = adStateOpen Then Xmain.gsDbDbf.Close
'    Xmain.gsDbDbf.CursorLocation = adUseClient
'    Xmain.gsConStrDbf = "Provider=Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source = " & mId(Xmain.gsDataDbf, 2, Len(Xmain.gsDataDbf) - 2) & ".mdb;Jet OLEDB:Database Password=Uma;"
'    Xmain.gsDbDbf.ConnectionString = Xmain.gsConStrDbf
'    Xmain.gsDbDbf.CommandTimeout = 0
'    Xmain.gsDbDbf.ConnectionTimeout = 0
'    Xmain.gsDbDbf.Open
'
'    XStd.WaitProcess False
'    Screen.MousePointer = vbNormal
'    If Err.Number <> 0 Then
'        MsgBox "All other users must shut down..", vbCritical + vbOKOnly, "Database sharing"
'    Else
'        MsgBox "All databases successfully conditioned.", vbExclamation + vbOKOnly, "Nature"
'    End If
'End Sub
'
'Public Sub CompactTheDatabase(ByVal strSource As String, ByVal strDest As String, Optional ByVal bPass As Boolean = False)
'    If Dir(strDest) <> "" Then Kill strDest ' Delete the .cpt file if it exists.
'    If bPass = False Then
'        ' Compacts and encrypts database.
'        DBEngine.CompactDatabase strSource, strDest, dbLangGeneral, dbEncrypt
'    Else
'        ' Compacts and encrypts database which has a password.
'        DBEngine.CompactDatabase strSource, strDest, dbLangGeneral, dbEncrypt, ";pwd=Uma"
'    End If
'    Kill strSource              ' Delete the old database.
'    Name strDest As strSource   ' Rename the compacted database.
'End Sub

'Function FlexGridPrintHRD(mmGrid As Object, Optional ByVal mString, Optional ByVal mAccount As String = "", Optional ByVal mmOffset As Integer = 0, Optional ByVal mNewPage As Boolean = True, Optional ByVal ShowGridPrint As Boolean = True) As Long
'    Dim Prn As Printer, n As Integer, xIn As Integer
'    Dim mGrid As Object, mOffset As Integer
'    Dim HeadingLine1, HeadingLine2, HeadingLine3, HeadingLine4, HeadingLine5
'    Dim mPrintDraft, CmpRs As New ADODB.Recordset
'    Dim BranchRs As New ADODB.Recordset
'    Dim FrmRs As New ADODB.Recordset, FormRs As New ADODB.Recordset
'    Dim mFrmWidth, mFrmHeight, mFrmTop, mFrmLeft, mFrmBottom, mFrmRight
'    Dim mDiv, MSec, mGridTotals, mGridExtend, mGridHor, mGridVer
'    Dim mBodyHeight, mBodyStart, mBodyEnd, mCopy, mTotalNo
'    Dim mPullCtrls, mCheck, mCheckNo, mGridWidth, MaxGridWidth, mFontStr, mColorStr
'    Dim mValues(), mTotal()
''    On Error Resume Next
''    If Dir(xMain.gsAppPath + "\PrintDot.txt") <> "" Then
''        gsPrintDot = True
''        FlexGridPrint = FlexDotPrint(mGrid, HeadingLine1, HeadingLine2, HeadingLine3, mOffset, mNewPage)
''        Exit Function
''    End If
'    Set mGrid = mmGrid
'    mGrid.Tag = mmGrid.Tag
'    mOffset = mmOffset
''    If mString = "" Then
'    HeadingLine1 = ""
'    HeadingLine2 = ""
'    HeadingLine3 = ""
'    HeadingLine4 = ""
'    HeadingLine5 = ""
'    If Not IsMissing(mString) Then
'        HeadingLine1 = mString(0)
'        If UBound(mString) > 0 Then HeadingLine2 = mString(1)
'        If UBound(mString) > 1 Then HeadingLine3 = mString(2)
'        If UBound(mString) > 2 Then HeadingLine4 = mString(3)
'        If UBound(mString) > 3 Then HeadingLine5 = mString(4)
'    End If
'    Set mmGrid = Nothing
'    Set mString = Nothing
'    '
'    ' If continuous printing is required don't display form again & again.
'    ' Can be displayed if Showgridprint is set to False in Flexgridprint. - Sam
'    If ShowGridPrint = True Then
'        mCode = mGrid.Tag
'        mCopies = 1
'        Load frmGridPrint
''        SetColours frmGridPrint, False
'        frmGridPrint.cformat = mGrid.Tag
'        Dim mRss As New ADODB.Recordset
'        mRss.Open "Select * from TfatSearch Where Code='" + mGrid.Tag + "' Order By Sno;", Xmain.gsnTfat, adOpenStatic, adLockReadOnly
'        If Not mRss.BOF Then
'            frmGridPrint.optOrient(0).Value = Not mRss!PageOrient
'            frmGridPrint.optOrient(1).Value = Not frmGridPrint.optOrient(0).Value
'        End If
'        mRss.Close
'        Set mRss = Nothing
'        frmGridPrint.Show vbModal
'        If frmGridPrint.Tag = "S" Then
'            If frmGridPrint.optPrint(0) Then
'                Unload frmGridPrint
'                Set frmGridPrint = Nothing
'                PrvGridPrint mGrid, HeadingLine1, HeadingLine2, HeadingLine3
'                Exit Function
'            Else
'                mCode = frmGridPrint.cboFormat.Text
'                If Trim(mCode) = "" And mGrid.Tag <> "" Then mCode = mGrid.Tag
'                mZoom = frmGridPrint.txtZoom.Text
'                mOrient = frmGridPrint.optOrient(0)
'                mCopies = frmGridPrint.txtCopies.Text
'                If mZoom <= 10 Then mZoom = 0
'            End If
'            ' check whether to print in draft.
'            If frmGridPrint.optQuality(0) = True Then
'                mPrintDraft = xPrint.CheckDraftPrint()
'            Else
'                mPrintDraft = False
'            End If
'            If frmGridPrint.cboPrinter.Text <> "" Then
'                For Each Prn In Printers
'                    If Prn.DeviceName = frmGridPrint.cboPrinter.Text Then
'                        Set Xmain.StdPrinter = Prn
'                        Set Printer = Prn
'                        Exit For
'                    End If
'                Next
'            End If
'        Else
'            Unload frmGridPrint
'            Set frmGridPrint = Nothing
'            Exit Function
'        End If
'        Unload frmGridPrint
'        Set frmGridPrint = Nothing
'    End If
'    '
'    ' set the printer selected for printing.
''    Set Printer = StdPrinter
'    '
'    XStd.IamReady "Please wait..Printing.."
''    xStd.WaitProcess True, "Printing.."    ' can't show non modal form on modal form
'    mGrid.Redraw = False
''    mCode = mGrid.Tag
'    CmpRs.Open "TfatComp", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly
'    CmpRs.Find "Code='" + Xmain.gsCurComp + "'"
'    BranchRs.Open "TfatBranch", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly
'    BranchRs.Find "Code='" + Xmain.gsCurBranch + "'"
'    FrmRs.Open "Select * from TfatFormats Where Code='" + mCode + "';", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly
'    '
'    If FrmRs.RecordCount = 0 Then
'        FrmRs.Close
'        FrmRs.Open "Select * from TfatFormats Where Code='Default Report';", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly
'    End If
'    '
'    With FrmRs
'        .MoveFirst
'        mFrmWidth = !Width
'        mFrmHeight = !Height
'        mFrmTop = !TopMargin
'        mFrmBottom = !BottomMargin
'        mFrmLeft = !LeftMargin
'        mFrmRight = !RightMargin
'        mDiv = !Dividers
'        MSec = !Sections
'        mGridTotals = !GridTotals
'        mGridExtend = !GridExtend
'        mGridHor = !GridHor
'        mGridVer = !GridVer
'
'        .Close
'    End With
'    FrmRs.Open "Select * from TfatForm Where Format='" + mCode + "' Order by y1,x1;", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly
'    If FrmRs.RecordCount = 0 Then
'        FrmRs.Close
'        FrmRs.Open "Select * from TfatForm Where Format='Default Report'  Order by y1,x1;", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly
'    End If
'    mBodyHeight = val(mId(MSec, 13, 6))
'    mBodyStart = val(mId(mDiv, 7, 5))
'    mBodyEnd = val(mId(mDiv, 13, 5))
'
'    On Error Resume Next    'Dotmatrix printers does not support zoom-sam.
'    ' zoom adjustments
'    If mZoom <> 0 Then
'        mFrmWidth = mFrmWidth + (mFrmWidth * mZoom / 100)
'        mFrmHeight = mFrmHeight + (mFrmHeight * mZoom / 100)
'        mFrmTop = mFrmTop + (mFrmTop * mZoom / 100)
'        mFrmBottom = mFrmBottom + (mFrmBottom * mZoom / 100)
'        mFrmLeft = mFrmLeft + (mFrmLeft * mZoom / 100)
'        mFrmRight = mFrmRight + (mFrmRight * mZoom / 100)
'        mBodyHeight = mBodyHeight + (mBodyHeight * mZoom / 100)
'        mBodyStart = mBodyStart + (mBodyStart * mZoom / 100)
'        mBodyEnd = mBodyEnd + (mBodyEnd * mZoom / 100)
'    End If
'    On Error GoTo 0
'    '
'    If Not mOrient Then ' Landscape
'        If mAutoWidth Then mGrid.Width = mFrmHeight - mFrmRight - mFrmLeft - 150
'    Else    ' Portrait
'        If mAutoWidth Then mGrid.Width = mFrmWidth - mFrmRight - mFrmLeft - 150
'    End If
'    '
'    If mSlip And mAutoWidth Then
'        With mGrid
'            .ColWidth(0) = .Width * 30 / 100
'            .ColWidth(1) = .Width * 20 / 100
'            .ColWidth(2) = .Width * 30 / 100
'            .ColWidth(3) = .Width * 20 / 100
'        End With
'    End If
'    mPullCtrls = 0  'mBodyEnd
'    mCheck = mFrmLeft
'    mCheckNo = 0
'    ReDim mCarray(0)
'    ReDim mGridArray(0)
'    ReDim mGridTotArr(0)
'    With mGrid
'        mGridWidth = 0
'        For n = 0 To .Cols - 1
'            ReDim Preserve mGridTotArr(n)
'            mGridTotArr(n) = 0
'            If .ColWidth(n) > 0 Then
'                mCheck = mCheck + .ColWidth(n) + 40
'                If mCheck > IIf(Not mOrient, mBodyEnd, mFrmWidth) Then
'                    mCheckNo = mCheckNo + 1
'                    mGridWidth = .ColWidth(n) + 40
'                    mCheck = mFrmLeft + .ColWidth(n) + 40
'                    ReDim Preserve mCarray(mCheckNo)
'                    ReDim Preserve mGridArray(mCheckNo)
'                    mGridArray(mCheckNo) = mGridWidth
'                    mCarray(mCheckNo) = n
'                Else
'                    mGridWidth = mGridWidth + .ColWidth(n) + 40
'                    mGridArray(mCheckNo) = mGridWidth
'                End If
'            End If
'        Next
'    End With
'    MaxGridWidth = mGridArray(0)
'    For n = 1 To UBound(mGridArray)
'        If mGridArray(n) > MaxGridWidth Then
'            MaxGridWidth = mGridArray(n)
'        End If
'    Next
'    '
'    On Error GoTo PrintErr  'Resume Next
'    If ShowGridPrint = True Then
'        If mZoom <> 0 Then Printer.Zoom = mZoom
'        If Not mOrient Then ' Landscape
'            Printer.Orientation = 2
'            If MaxGridWidth + mFrmLeft > mFrmWidth Then
'                mBodyHeight = mFrmWidth - mFrmTop - mFrmBottom - val(Left(MSec, 6)) - val(mId(MSec, 25, 6)) ' w-t-b-header----footer    'Val(Mid(mSec, 7, 6)) - Val(Mid(mSec, 19, 6)) -
'                mPullCtrls = mBodyEnd - mBodyHeight   'mPullCtrls - mBodyHeight
'                mBodyEnd = mBodyEnd - mPullCtrls
'            End If
'            Printer.Width = mFrmHeight
'            Printer.Height = mFrmWidth
'    '        If mAutoWidth Then mGrid.Width = mFrmHeight - mFrmRight
'        Else    ' Portrait
'            Printer.Orientation = 1
'            Printer.Width = mFrmWidth
'            Printer.Height = mFrmHeight
'    '        If mAutoWidth Then mGrid.Width = mFrmWidth - mFrmRight - mFrmLeft + 120
'        End If
'        On Error GoTo 0
'    End If
'    '
'    mCopy = 1
'    mTotalNo = mCheckNo
'    mCopy = 1
'    Dim F As Integer
'    ReDim mFontArr(0)
'    mFontStr = "{\fonttbl"
'    mColorStr = "{\colortbl"
'    Dim m, x, mStr
'    Do While mCopy <= mCopies
'        With FrmRs
'            .MoveFirst
'            n = 0
'            m = 0
'            x = 0
'            F = 0
'            mStr = ""
'            ReDim mArrRs(2)
'            mArrRs(0) = "EMPLOYEE"
'            mArrRs(1) = "MONTHLYLEAVE"
'            mArrRs(2) = "EMPLOYEELEAVE"
'            Do While Not .EOF
'                ReDim Preserve mValues(n)
'                mValues(n) = !Caption
'                If XStd.Between(!y1, mBodyStart, mBodyEnd) Then
'                    ReDim Preserve mTotal(m)   ' Column totals
'                    mTotal(m) = 0
'                    m = m + 1
'                End If
'         '       ExtractRs !Equation     '   Store table names in an array (mArrRs) from the field name e.g. Sales.Amt
'                If Trim(!FontName) <> "" Then
'                    If XStd.ArrFind(!FontName, mFontArr) = -1 Then
'                    ReDim Preserve mFontArr(F)
'                        mFontArr(F) = !FontName
'                        mFontStr = mFontStr + "{\f" & F & "\fswiss\fprq2 " + mFontArr(F) + ";}"
'                        F = F + 1
'                    End If
'                End If
'                mStr = Right(Hex(!ForeColor), 6)
'                mStr = "\red" & val("&H" & Right(mStr, 2)) & "\green" & val("&H" & mId(mStr, 3, 2)) & "\blue" & val("&H" & Left(mStr, 2))
'                If InStr(mColorStr, mStr) = 0 Then
'                    mColorStr = mColorStr & mStr
'                End If
'                n = n + 1
'                .MoveNext
'            Loop
'            mFontStr = mFontStr + "}"
'            mColorStr = mColorStr + "}" + vbCrLf + "\deflang1033\pard"
'        End With
'        '
'        ' Open recordsets from the array
'        On Error Resume Next
'        If FormRs.State = adStateOpen Then FormRs.Close
'        FormRs.Open "Select * from TfatDbf", Xmain.gsDbSet, adOpenStatic, adLockReadOnly
'        ReDim mRs(UBound(mArrRs))
'        Dim mIndex
'        For m = 0 To UBound(mRs)
'            If mArrRs(m) <> "" Then
'                If mRs(m).State = adStateOpen Then mRs(m).Close
'                If UCase(mArrRs(m)) = "EMPLOYEE" Then mIndex = m
'                FormRs.MoveFirst
'                FormRs.Find "Fle='" + mArrRs(m) + "'"
'                If (Not FormRs.EOF) Then
'                    If UCase(FormRs!DbName) <> "NTFATSET" Then
'                        Select Case UCase(FormRs!xCessKey)
'                        Case "EMPID"
'                            'mRs(m).Open "Select * from [" + mArrRs(m) + "] where EmpId='" + mAccount + "' And Branch='" + xMain.gsCurBranch + "'", xMain.gsDbDbf, adOpenStatic, adLockReadOnly
'                            mRs(m).Open "Select * from [" + mArrRs(m) + "] where EmpId='" + mAccount + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
'                            If Err.Number <> 0 Then         ' if the branch field is not found in the table
'                                mRs(m).Open "Select * from [" + mArrRs(m) + "] where EmpId='" + mAccount + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
'                            End If
'                            Err.Number = 0
'                        Case "CODE"
'                            mRs(m).Open "Select * from [" + mArrRs(m) + "] where Branch='" + Xmain.gsCurBranch + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
'                            mRs(m).Find "Code='" + mAccount + "'"
'                        Case Else
'                            If mArrRs(m) = "LOANDET" Then
'                                mRs(m).Open "Select EmpId,Sum(totlnbal) as TotalLnBal from LoanDet where DtIssue <= " & XStd.MmDdYy(mDate1) & " Group by EmpId", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'                            ElseIf mArrRs(m) = "MONTHLY" Then
'                                mRs(m).Open "Select * from Monthly where EmpId='" + mAccount + "' And MonDate=" & XStd.MmDdYy(mDate1), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'                            ElseIf mArrRs(m) = "MONTHLYLEAVE" Then
'                                mRs(m).Open "Select * from MonthlyLeave where SalType='S' And EmpId='" + mAccount + "' And MonDate=" & XStd.MmDdYy(mDate1), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
''                                mRs(m).Open "Select * from MonthlyLeave where EmpId='" + mAccount + "' And Branch='" & xMain.gsCurBranch & "' And " & xStd.MmDdYy(mDate1) & " Between FromDate And ToDate", xMain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'                            ElseIf mArrRs(m) = "EMPLOYEELEAVE" Then
'                                mRs(m).Open "Select * from EmployeeLeave where EmpId='" + mAccount + "' And Branch='" & Xmain.gsCurBranch & "' And " & XStd.MmDdYy(mDate1) & " Between FromDate And ToDate", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'                            Else
'                                mRs(m).Open "Select * from [" + mArrRs(m) + "] where Branch='" + Xmain.gsCurBranch + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
'                            End If
'                        End Select
'                    End If
'                Else
'                    mRs(m).Open "Select * from [" + mArrRs(m) + "] where Branch='" + Xmain.gsCurBranch + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
'                End If
'            End If
'        Next
'        On Error GoTo 0
'        FormRs.Close
'        ' Calculate leaves
'       Dim AdjDays, OTHours, OTDays, LeaveDays, TravelDays, HoliDays, WorkDays, PresentDays, ActualPrDays, HalfDays, QuarterDays, AbsentDays, WeekHolidays
'        WorkDays = 0
'        PresentDays = 0
'        ActualPrDays = 0
'        HalfDays = 0
'        QuarterDays = 0
'        AbsentDays = 0
'        WeekHolidays = 0
'        HoliDays = 0
'        TravelDays = 0
'        LeaveDays = 0
'        OTDays = 0
'        OTHours = 0
'        AdjDays = 0
'        xIn = XStd.ArrFind("MONTHLYLEAVE", mArrRs)
'        If xIn <> -1 Then
'            On Error Resume Next
'            If mRs(xIn).RecordCount > 0 Then
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='WD'"
'                WorkDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='P'"
'                PresentDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='AP'"
'                ActualPrDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='HD'"
'                HalfDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='QD'"
'                QuarterDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='A'"
'                AbsentDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='WH'"
'                WeekHolidays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='H'"
'                HoliDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='T'"
'                TravelDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='L'"
'                LeaveDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='OD'"
'                OTDays = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='OH'"
'                OTHours = mRs(xIn)!Days
'                mRs(xIn).MoveFirst
'                mRs(xIn).Find "Type='AD'"
'                AdjDays = mRs(xIn)!Days
'            End If
'            On Error GoTo 0
'        End If
'        '
'        On Error Resume Next
'        If mIndex <> -1 Then
''''            mRs(mIndex).MoveFirst
''''            xIn = xStd.ArrFind("ADDONMAS", mArrRs)
''''            If xIn <> -1 Then
''''                If mRs(xIn).RecordCount > 0 Then
''''                    mRs(xIn).MoveFirst
''''                    mRs(xIn).Find "EmpID='" + mRs(mIndex)!EmpID + "'"
''''                End If
''''            End If
'            Dim EmpFullName
'            If mRs(mIndex).EOF = False Then
'                mRs(mIndex).MoveFirst
'                EmpFullName = Trim(mRs(mIndex)!EName) + " " + Trim(mRs(mIndex)!EFName) + " " + Trim(mRs(mIndex)!ESName)
'            End If
'            xIn = XStd.ArrFind("CATEGORY", mArrRs)
'            If xIn <> -1 Then
'                If mRs(xIn).RecordCount > 0 Then
'                    mRs(xIn).MoveFirst
'                    mRs(xIn).Find "CateNo='" + mRs(mIndex)!CateNo + "'"
'                End If
'            End If
'            xIn = XStd.ArrFind("BANK", mArrRs)
'            If xIn <> -1 Then
'                If mRs(xIn).RecordCount > 0 Then
'                    mRs(xIn).MoveFirst
'                    mRs(xIn).Find "BKCode='" + mRs(mIndex)!BKCode + "'"
'                End If
'            End If
'            xIn = XStd.ArrFind("DEPT", mArrRs)
'            If xIn <> -1 Then
'                If mRs(xIn).RecordCount > 0 Then
'                    mRs(xIn).MoveFirst
'                    mRs(xIn).Find "DeptNo='" + mRs(mIndex)!DeptNo + "'"
'                End If
'            End If
'            xIn = XStd.ArrFind("GRADE", mArrRs)
'            If xIn <> -1 Then
'                If mRs(xIn).RecordCount > 0 Then
'                    mRs(xIn).MoveFirst
'                    mRs(xIn).Find "GradeNo='" + mRs(mIndex)!GradeNo + "'"
'                End If
'            End If
'            xIn = XStd.ArrFind("RELIGION", mArrRs)
'            If xIn <> -1 Then
'                If mRs(xIn).RecordCount > 0 Then
'                    mRs(xIn).MoveFirst
'                    mRs(xIn).Find "ReligionNo='" + mRs(mIndex)!ReligionNo + "'"
'                End If
'            End If
'            xIn = XStd.ArrFind("POST", mArrRs)
'            If xIn <> -1 Then
'                If mRs(xIn).RecordCount > 0 Then
'                    mRs(xIn).MoveFirst
'                    mRs(xIn).Find "PostNo='" + mRs(mIndex)!PostNo + "'"
'                End If
'            End If
'        End If
'        '
'        mCheckNo = mTotalNo
'        Dim IntX, Q, R, PageNo
'        For IntX = 0 To UBound(mCarray)
'            Q = mCarray(IntX)
'            If UBound(mCarray) > IntX Then
'                R = mCarray(IntX + 1) - 1
'            Else
'                R = mGrid.Cols - 1
'            End If
'            PageNo = 1
'            '
'            On Error GoTo mEnd
'            ' print the top portion (Before Grid)
'            PrintGridTop True   ', mNames   ', mArrRs
'            ' print the column headings for Grid/Body
'            PrintGridHead   ' mNames, ArrRs
'            ' print the Grid/Body
'            PrintGridBody   'mNames, ArrRs
'            ' print the Bottom portion (After Grid)
'            PrintGridTop False  ', mNames, ArrRs
'            If mNewPage Then
'                Printer.NewPage
'                FlexGridPrint = 0
'            Else
'                FlexGridPrint = Printer.CurrentY + 100
'            End If
'            If mCheckNo > 0 Then mCheckNo = mCheckNo - 1
'            On Error GoTo 0
'        Next         'IntX
'        mCopy = mCopy + 1
'    Loop    ' mCopies
'mEnd:
'    If mNewPage Then Printer.EndDoc
'    FrmRs.Close
'    Set FrmRs = Nothing
'    CmpRs.Close
'    Set CmpRs = Nothing
'    BranchRs.Close
'    Set BranchRs = Nothing
'    mGrid.Redraw = True
''    xStd.WaitProcess False
'    XStd.IamReady
'    Exit Function
'PrintErr:
'    If Err.Number = 484 Then
'        Screen.MousePointer = vbNormal
'        XStd.nMsgBox "Problem getting the Printer Information..Printer may not be configured properly..", vbCritical + vbOKOnly
'    ElseIf Err.Number = 380 Then
'        Resume Next
'    Else
'        Screen.MousePointer = vbNormal
'        If XStd.nMsgBox(Err.Description, vbRetryCancel + vbInformation) = vbRetry Then
'            Resume
'            Screen.MousePointer = vbHourglass
'        End If
'    End If
'    On Error Resume Next
'    mGrid.Redraw = True
'    On Error GoTo 0
'    XStd.IamReady
'End Function

Public Sub SetTfatMenu()
'    SetTfatMenuTree
End Sub

Public Sub SetMainMenu()
'    SetMainMenuTree
End Sub

' Assets - New Type ????
Public Sub CallForm(ByVal mstr As String, Optional ByVal mTDS As Boolean = False, Optional ByVal mBranch As String = "")
    Dim mOp As String, mMain As String, mSub As String, mType As String
    On Error GoTo mDataViewError
    XStd.PlaySound "Button"
    XStd.IamReady "Please wait..Loading.."
    If mBranch = "" Then mBranch = Xmain.gsCurBranch
    mOp = Left(mstr, 1)
    mMain = Mid(mstr, 2, 2)
    mSub = Mid(mstr, 4, 2)
    mType = Mid(mstr, 6, 3)
    mstr = XStd.PadR(mBranch, 6, " ") + mstr
    '
    Dim mrs As New ADODB.Recordset, mExtApp As String
    mrs.CursorLocation = adUseClient
    mrs.Open "Select AddCond,EditCond,DeleteCond,PrintCond,ExternalApp from DocTypes Where Branch='" + Xmain.gsCurBranch + "' And Code='" + mType + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If mrs.EOF = False Then
        mExtApp = Trim(mrs!ExternalApp)
        If CheckDocCond(Trim(mrs!AddCond)) = False Then Exit Sub
        If CheckDocCond(Trim(mrs!EditCond)) = False Then Exit Sub
        If CheckDocCond(Trim(mrs!DeleteCond)) = False Then Exit Sub
        If CheckDocCond(Trim(mrs!PrintCond)) = False Then Exit Sub
    End If
    mrs.Close
    Set mrs = Nothing
    '
    If mExtApp <> "" Then
        Shell Xmain.gsAppPath + "\" + mExtApp & " " & Xmain.gsYearCode & Xmain.gsCurBranch & XStd.PadL(Xmain.gsUserId, 10, " ") & Xmain.gsCurComp & Xmain.gsPeriod & mstr, vbMaximizedFocus
        XStd.IamReady
        Exit Sub
    End If
    '
    Select Case mMain
    Case "AG"
'        If mSub = "SG" Or mSub = "PG" Then
'            If Not IsLoaded("frmEnquiry") Then
'                frmEnquiry.Tag = mStr
'                frmEnquiry.Show
'            Else
'                XStd.nMsgBox "Option already Active..", vbInformation + vbOKOnly
'                frmEnquiry.ZOrder 0
'            End If
'        End If
    Case "SL"
'        If mSub = "ES" Or mSub = "QS" Or mSub = "OS" Or mSub = "PI" Then
'            If Not IsLoaded("frmEnquiry") Then
'                frmEnquiry.Tag = mStr
'                frmEnquiry.Show
'            Else
'                XStd.nMsgBox "Option already Active..", vbInformation + vbOKOnly
'                frmEnquiry.ZOrder 0
'            End If
'        ElseIf mSub = "US" Then
'            Load frmCounterSales
'            frmCounterSales.Tag = mStr
'            FindOption frmCounterSales.Name
'            frmCounterSales.Show
'        Else
'            If Not IsLoaded("frmSales") Then
'                frmSales.Tag = mStr
'                frmSales.Show
'            Else
'                XStd.nMsgBox "Option already active..", vbInformation + vbOKOnly
'                frmSales.ZOrder 0
'            End If
'        End If
    Case "PR"
'        If mSub = "IP" Then
'            frmIndents.mListMode = mTds
'            Load frmIndents
'            frmIndents.Tag = mStr
'            FindOption frmIndents.Name
'            frmIndents.Show
'        ElseIf InStr("EP  QP  OP", mSub) Then
'            If Not IsLoaded("frmEnquiry") Then
'                frmEnquiry.Tag = mStr
'                frmEnquiry.Show
'            Else
'                XStd.nMsgBox "Option already Active..", vbInformation + vbOKOnly
'                frmEnquiry.ZOrder 0
'            End If
'        Else
'            If Not IsLoaded("frmPurchase") Then
'                frmPurchase.Tag = mStr
'                frmPurchase.Show
'            Else
'                XStd.nMsgBox "Option already Active..", vbInformation + vbOKOnly
'                frmPurchase.ZOrder 0
'            End If
'       End If
    Case "RC", "PM", "JV", "MV", "PV"
'        If mMain = "PM" Or mMain = "RC" Then
'            Dim mRs As New ADODB.Recordset, mMode As Byte
'            mMode = 0
'            mRs.CursorLocation = adUseClient
'            mRs.Open "Select Code,PayMode from DocTypes where Branch='" + mBranch + "' And Code='" + mType + "'", xMain.gsDbDbf, adOpenStatic, adLockReadOnly
'            mMode = mRs!PayMode
'            mRs.Close
'            Set mRs = Nothing
'            Select Case mMode
'            Case 0
'                If Not IsLoaded("frmCashBank") Then
'                    frmCashBank.Tag = mStr
'                    frmCashBank.Show
'                Else
'                    frmCashBank.ZOrder 0
'                End If
'            Case 1
'                If Not IsLoaded("frmCashBankTDS") Then
'                    frmCashBankTDS.Tag = mStr
'                    frmCashBankTDS.Show
'                Else
'                    frmCashBankTDS.ZOrder 0
'                End If
'            Case 2
'                If Not IsLoaded("frmCashBankBranch") Then
'                    frmCashBankBranch.Tag = mStr
'                    frmCashBankBranch.Show
'                Else
'                    frmCashBankBranch.ZOrder 0
'                End If
'            End Select
'        Else
'            If Not IsLoaded("frmCashBank") Then
'                frmCashBank.Tag = mStr
'                frmCashBank.Show
'            Else
'                XStd.nMsgBox "Option already Active..", vbInformation + vbOKOnly
'                frmCashBank.ZOrder 0
'            End If
'        End If
    Case "IV"
'        Select Case mSub
'        Case "PP"   'Production planning
'            Load frmProduction
'            frmProduction.Tag = mStr
'            FindOption frmProduction.Name
'            frmProduction.Show
'        Case "GT"   'goods transfer
'            Load frmTransfer
'            frmTransfer.Tag = mStr
'            FindOption frmTransfer.Name
'            frmTransfer.Show
'        Case "IS", "FS"  'issue/Receipt to/from sub-contractor
'            If Not IsLoaded("frmSubCont") Then
'                frmSubCont.Tag = mStr
'                frmSubCont.Show
'            Else
'                XStd.nMsgBox "Option already Active..", vbInformation + vbOKOnly
'                frmSubCont.ZOrder 0
'            End If
'        Case "MB"   'mfg by BOM
'            Load frmMfgBOM
'            frmMfgBOM.Tag = mStr
'            FindOption frmMfgBOM.Name
'            frmMfgBOM.Show
'        Case "IA", "MP"   'direct mfg/Inventory Adjustments
'            If Not IsLoaded("frmMfgDrct") Then
'                frmMfgDrct.Tag = mStr
'                frmMfgDrct.Show
'            Else
'                XStd.nMsgBox "Option already Active..", vbInformation + vbOKOnly
'                frmMfgDrct.ZOrder 0
'            End If
'        Case "WO"   'Work Order
'            Load frmWorkOrder
'            frmWorkOrder.Tag = mStr
'            FindOption frmWorkOrder.Name
'            frmWorkOrder.Show
'        End Select
    End Select
mDataViewError:
    XStd.PlayGenie
    XStd.IamReady
End Sub



Public Sub xMainFillForFinance()
    Dim mDataBase As String, Cnndatabase As New ADODB.Connection
    Dim msqlserver As String, mPwd As String
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mDataBase = rsmain.Fields("databasename")
        msqlserver = rsmain.Fields("servername")
        'msoftware = rsmain.Fields("software")
         Xmain.gsHwSerial = rsmain.Fields("hwserial")
        'xMain.gsHwSerial = rsmain.Fields("hwserial2")
        'YearStDate = rsmain.Fields("yearstdate")
        'YearEdDate = rsmain.Fields("yeareddate")
        'If gYearCode <> "" Then
        '    YearStDate = "01-Apr-" + Right(gYearCode, 4)
        '    YearEdDate = "31-Mar-" + Right(CStr(Val(gYearCode) + 1), 4)
        'End If
        gNature001 = rsmain.Fields("nature001")
        gnTfatSet = rsmain.Fields("ntfatset")
        gDataBaseGen = gnTfatSet
        gDataBaseGenStr = gnTfatSet + ".Dbo."
        Xmain.gsCurBranch = rsmain!Branch
        'mPwd = IIf(IsNull(rsmain!Password) = True, "", rsmain!Password)
    End If
    'gYearcode = findyearcode(Yearstdate)
    rsmain.Close
    Cnndatabase.Close
    Dim mconnstr As String
    
    'YearStDate = "01-Apr-" + Right(gYearCode, 4)
    'YearEdDate = "31-Mar-" + CStr(Val(Right(gYearCode, 4)) + 1)

    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + msqlserver + ";Initial Catalog=" + mDataBase + ";Password = " + IIf(Trim(mPwd) <> "", " '" + mPwd + "'", "") + ";"
    Xmain.gsDbDbf.ConnectionString = mconnstr
    Xmain.gsDbDbf.Open
    Xmain.gsConStrDbf = mconnstr
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + msqlserver + ";Initial Catalog=" + gnTfatSet + ";Password = " + IIf(Trim(mPwd) <> "", " '" + mPwd + "'", "") + ";"
    Xmain.gsConStrStd = mconnstr
    Xmain.gsDbSet.ConnectionString = mconnstr
    Xmain.gsDbSet.Open
    
    
    
    'Below is require parameter
    'xMain.gsCurrency
    'xMain.gsReadOnly
    'xMain.gsDbDbf
    'xMain.gsLoginDate
    'xMain.gdtLastDate
    'xMain.gpCheque - Cheque Incremental
    'xMain.gpBalance - Show account balance
    'xMain.gsUserId
    'xMain.gsYearCode
    'xMain.gsHwSerial
    'xMain.gsCurrDec
    'xMain.gsLocation
    'xMain.gpTDSApplicable  - Pick From ControlPara
    'xMain.gpAutoAddNew =Alsways False
    'xMain.gsLoginValue
    'xMain.gsAccess = always false
    'xMain.gsAppPath = App.Path
    'xMain.gsWorkStation
    'xMain.gsConStrStd = Pass connetion string of ntfatset
    'xMain.gsCurComp
    Xmain.gsDataDbf = mDataBase
    Xmain.gsCurrency = "INR"
    Xmain.gsReadOnly = False
    Xmain.gsLoginDate = GetDate
    Xmain.gdtLastDate = GetDate
    Xmain.gpCheque = False       ' Cheque Incremental
    'Xmain.gpBalance = True       ' - Show account balance
    Xmain.gsUserId = "Super"
    Xmain.gsYearCode = "00101042012"
    Xmain.gsHwSerial = "SPL501"
    Xmain.gsCurrDec = 2
    'Xmain.gsLocation = "RS"
    Xmain.gpTDSApplicable = True      ' - Pick From ControlPara
    Xmain.gpAutoAddNew = False           'Alsways False
    Xmain.gsLoginValue = "20110425"
    Xmain.gsAccess = False      'always false
    Xmain.gsAppPath = App.Path
    Xmain.gsWorkStation = "S"
    Xmain.gsCurComp = "001"
    Xmain.gsLoginDate = GetDate
End Sub

Public Function GetDate() As String
    Dim mstr As String
    GetDate = Format(FindValue("Select Getdate()"), "dd-mmm-yyyy")
End Function

Public Function FindValue(mstr As String) As String
    FindValue = ""
    Dim rsData As New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        FindValue = rsData.Fields(0).Value
    End If
    rsData.Close
End Function


Public Function MMddYY(mDate As String)
    MMddYY = Format(mDate, "dd-mmm-yyyy")
End Function

Public Function FindValuenTfatSet(mstr As String) As String
    FindValuenTfatSet = ""
    Dim rsData As New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.Open mstr, Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        FindValuenTfatSet = rsData.Fields(0).Value
    End If
    rsData.Close
End Function
Public Function comboboxaddfromdata(cmbdata As ComboBox, mSqlStr As String, fldname As String)
    cmbdata.Clear
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open mSqlStr, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If rscnn.EOF = False Then
        rscnn.MoveFirst
        If fldname <> "" Then
            Do Until rscnn.EOF
                cmbdata.AddItem rscnn.Fields(fldname)
                rscnn.MoveNext
            Loop
        Else
            Do Until rscnn.EOF
                cmbdata.AddItem rscnn.Fields(0)
                rscnn.MoveNext
            Loop
        End If
    End If
    rscnn.Close
End Function
Public Function OpenRsView(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, Optional ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
End Function
'VB PROGRAM TO CONVERT THE NUMBER TO WORD
'AUTHOR - RAJIV DUA (IMPACT TEAM)
'DATE - 22nd APRIL 2001
'Updated for new requirements - 3rd March 2004 (RAJIV DUA)


 '****************' Main Function *'****************
Public Function SpellNumber(ByVal MyNumber)
    Dim Rupees, Paisas, Temp
    Dim DecimalPlace, Count
    ReDim Place(9) As String
    Place(2) = " Thousand "
    Place(3) = " Lakh " '
    Place(4) = " Crores "
    Place(5) = " Trillion "
    MyNumber = Trim(Str(MyNumber))     ' Position of decimal place 0 if none
    ' Expand the logic to 999 crores from 9 lacs
    If (MyNumber > 999999999.99) Then
    'If (MyNumber > 999999.99) Then
     SpellNumber = "Digit excced Maximum limit"
     Exit Function
    End If
    DecimalPlace = InStr(MyNumber, ".")
    'Convert Paisas and set MyNumber to rupees amount
    If DecimalPlace > 0 Then
        Paisas = GetTens(Left(Mid(MyNumber, DecimalPlace + 1) & "00", 2))
        MyNumber = Trim(Left(MyNumber, DecimalPlace - 1))
        End If
    Count = 1
    Dim iTemp As Integer
    Do While MyNumber <> ""
       If (Count >= 2) Then
         iTemp = Right(MyNumber, 2)
        Else
         If (Len(MyNumber) = 2) Then
            iTemp = Right(MyNumber, 2)
         ElseIf (Len(MyNumber) = 1) Then
            iTemp = Right(MyNumber, 1)
         Else
            iTemp = Right(MyNumber, 3)
         End If
        End If
        If iTemp > 99 Then
            iTemp = Right(MyNumber, 3)
            Temp = GetHundreds(iTemp)
        ElseIf iTemp <= 99 And iTemp > 9 Then
            iTemp = Right(MyNumber, 2)
            Temp = GetTens(iTemp)
        ElseIf iTemp < 10 Then
            iTemp = Right(MyNumber, 2)
            Temp = GetDigit(iTemp)
        End If
      'end if
       If Temp <> "" Then
         Rupees = Temp & Place(Count) & Rupees
       End If
       'If Len(MyNumber) > 3 Then
       If Count = 2 Then
            If Len(MyNumber) = 1 Then
             MyNumber = ""
            Else
            MyNumber = Left(MyNumber, Len(MyNumber) - 2)
            End If
       ElseIf Count = 3 Then
            If Len(MyNumber) >= 3 Then
                 MyNumber = Left(MyNumber, Len(MyNumber) - 2)
            Else
                MyNumber = ""
            End If
        ElseIf Count = 4 Then
          MyNumber = ""
       Else
            If Len(MyNumber) <= 2 Then
                MyNumber = ""
            Else
                MyNumber = Left(MyNumber, Len(MyNumber) - 3)
            End If
       End If
            Count = Count + 1
     Loop
    Select Case Rupees
        Case ""
            Rupees = "No Rupees"
        Case "One"
            Rupees = "One Rupee"
        Case Else
            Rupees = " Rupees " & Rupees
    End Select
    Select Case Paisas
        Case ""
            Paisas = ""
        Case "One"
            Paisas = " and One Paisa"
        Case Else
            Paisas = " and " & Paisas & " Paisas"
    End Select
    SpellNumber = Rupees & Paisas & " Only"
    iLoop = 0
    End Function
'*******************************************
' Converts a number from 100-999 into text *
'*******************************************
Function GetHundreds(ByVal MyNumber)
    Dim Result As String
    If Val(MyNumber) = 0 Then Exit Function
    MyNumber = Right("000" & MyNumber, 3)     'Convert the hundreds place
    If Mid(MyNumber, 1, 1) <> "0" Then
        If (iLoop > 0) Then
         Result = GetDigit(Mid(MyNumber, 1, 1)) & " Lac "
         iLoop = 0
        Else
         Result = GetDigit(Mid(MyNumber, 1, 1)) & " Hundred "
         iLoop = iLoop + 1
        End If
    End If
    'Convert the tens and ones place
    If Mid(MyNumber, 2, 1) <> "0" Then
        Result = Result & GetTens(Mid(MyNumber, 2))
        Else
        Result = Result & GetDigit(Mid(MyNumber, 3))
        End If
    GetHundreds = Result
    End Function
'*********************************************
' Converts a number from 10 to 99 into text. *
'*********************************************
Function GetTens(TensText)
    Dim Result As String
    Result = ""           'null out the temporary function value
    If Val(Left(TensText, 1)) = 1 Then   ' If value between 10-19
        Select Case Val(TensText)
        Case 10: Result = "Ten"
            Case 11: Result = "Eleven"
            Case 12: Result = "Twelve"
            Case 13: Result = "Thirteen"
            Case 14: Result = "Fourteen"
            Case 15: Result = "Fifteen"
            Case 16: Result = "Sixteen"
            Case 17: Result = "Seventeen"
            Case 18: Result = "Eighteen"
            Case 19: Result = "Nineteen"
            Case Else
            End Select
      Else                                 ' If value between 20-99
        Select Case Val(Left(TensText, 1))
            Case 2: Result = "Twenty "
            Case 3: Result = "Thirty "
            Case 4: Result = "Forty "
            Case 5: Result = "Fifty "
            Case 6: Result = "Sixty "
            Case 7: Result = "Seventy "
            Case 8: Result = "Eighty "
            Case 9: Result = "Ninety "
            Case Else
        End Select
         Result = Result & GetDigit _
            (Right(TensText, 1))  'Retrieve ones place
            End If
      GetTens = Result
      End Function
'*******************************************
' Converts a number from 1 to 9 into text. *
'*******************************************
Function GetDigit(Digit)
    Select Case Val(Digit)
    Case 1: GetDigit = "One"
        Case 2: GetDigit = "Two"
        Case 3: GetDigit = "Three"
        Case 4: GetDigit = "Four"
        Case 5: GetDigit = "Five"
        Case 6: GetDigit = "Six"
        Case 7: GetDigit = "Seven"
        Case 8: GetDigit = "Eight"
        Case 9: GetDigit = "Nine"
        Case Else: GetDigit = ""
    End Select
End Function

