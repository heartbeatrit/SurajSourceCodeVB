Attribute VB_Name = "MainProcCommon"
Option Explicit
Dim Masrs As ADODB.Recordset, mPos As Integer
Public AccessDatabase As New ADODB.Connection
Public Function LoadedForms() As String
    Dim n As Integer
    For n = 0 To Forms.Count - 1
        If Left(UCase(Forms(n).Name), 4) <> "TFAT" And InStr("FRMMENU FRMWALLPAPER FRMDESKTOP TFATMAIN", UCase(Forms(n).Name)) = 0 Then
            LoadedForms = LoadedForms & Forms(n).Name & ", "
        End If
    Next n
End Function
Public Function UnLoadAll() As Boolean
    Dim i As Integer, n As Integer, sForms As String
    sForms = Trim(LoadedForms)
    If sForms = "" Then UnLoadAll = True: Exit Function
    If XStd.nMsgBox("Active options found!" & vbCrLf & sForms & vbCrLf & "Still Terminate?", vbYesNo) = vbYes Then
        UnLoadAll = True
    End If
End Function
Public Sub EditData(ByVal mOp As String, ByVal mcol As String, Optional ByVal mBranch As String = "")
    Dim mMain As String * 2, mSub As String * 2, UWork As String, n As Integer
    '
    XStd.IamReady "Loading..for " + IIf(mOp = "E", "Editing..", "Deletion..")
    If mBranch = "" Then mBranch = Xmain.gsCurBranch
    ' check if the mCol has branch within it
    ' mCol=branch+'^'+maintype+subtype+type+prefix+Srl
    n = InStr(mcol, "^")
    If n > 0 Then
        mBranch = Left(mcol, n - 1)
        mcol = Mid(mcol, n + 1)
    End If
    ' mCol=maintype+subtype+type+prefix+Srl
    mMain = Left(mcol, 2)
    mSub = Mid(mcol, 3, 2)
    ' Check whether editing rights is given to the user
    ' for the selected type.
    UWork = XStd.GetUserRights("%Type%" & Mid(mcol, 5, 3))  ' Type
    ' check access and edit rights
    If Left(UWork, 1) = "0" Or Mid(UWork, 3, 1) = "0" Then
        XStd.IamReady
        Exit Sub
    End If
    '
    XStd.PlaySound "ZoomIn"
    CallForm mOp + mcol, False, mBranch
    XStd.IamReady
End Sub

Sub FillColourScheme()
    Dim mrs As New ADODB.Recordset, n As Integer
    Dim mNode As Node, mstr As String
    '
    mrs.CursorLocation = adUseClient
    mrs.Open "Select Name,Code from ColourScheme Order by Name", Xmain.gsnTfat, adOpenStatic, adLockReadOnly, adCmdText
'    If xMain.gsModule = "L" Or xMain.gsModule = "N" Then
    On Error GoTo mError
    XStd.tfatmain.mnuScheme(1).Tag = 999
    XStd.tfatmain.mnuScheme(2).Tag = 999
    For n = 3 To XStd.tfatmain.mnuScheme.Count
        Unload XStd.tfatmain.mnuScheme(n)
    Next
    n = 3
    Do While Not mrs.EOF
        Load XStd.tfatmain.mnuScheme(n)
        XStd.tfatmain.mnuScheme(n).Visible = True
        XStd.tfatmain.mnuScheme(n).Caption = mrs!Name
        XStd.tfatmain.mnuScheme(n).Tag = mrs!Code
        If mrs!Code = Xmain.gsScheme Then XStd.tfatmain.mnuScheme(n).Checked = True
        n = n + 1
        mrs.MoveNext
    Loop
    mrs.Close
mError:
    Set mrs = Nothing
End Sub

Public Function FindOption(ByVal mFrm As String) As Single
    Dim n As Integer, mFindOption As Integer
    FindOption = -1
    mFrm = UCase(mFrm)
    For n = 0 To Forms.Count - 1
        If UCase(Forms(n).Name) = mFrm Then
            FindOption = n
            Exit For
        End If
    Next
    If FindOption > 0 Then
        XStd.PlaySound "Button"
        Forms(FindOption).Show
        Forms(FindOption).ZOrder 0
        Xmain.gsCurform = FindOption
    End If
End Function

Public Sub UpdateTabs(ByVal mOpt As String)
'    frmMenu.UpdateTabs mOpt
End Sub

Public Function IsLoaded(ByVal mForm As String) As Boolean
    Dim n As Integer
    mForm = UCase(mForm)
    IsLoaded = True
    For n = 0 To Forms.Count - 1
        If UCase(Forms(n).Name) = mForm Then Exit Function
    Next
    IsLoaded = False
End Function

Public Sub CloseAll()   'Close All Connections
    If Xmain.gsAccess Then
        If Xmain.gsDbDbf.State = adStateOpen Then Xmain.gsDbDbf.Close
        If Xmain.gsnTfat.State = adStateOpen Then Xmain.gsnTfat.Close
        If Xmain.gsDbSet.State = adStateOpen Then Xmain.gsDbSet.Close
        Set Xmain.gsDbDbf = Nothing
        Set Xmain.gsDbSet = Nothing
        Set Xmain.gsnTfat = Nothing
    End If
End Sub

Function GetstrType(mLstCtrl As Control, Optional ByVal mtable As String = "") As String
    Dim mDocCode As String
    Dim StrCond As String, n As Integer
    StrCond = "'"
    GetstrType = ""
    With mLstCtrl
        For n = 0 To .ListCount - 1         'Preparing String of DocTypes
            If .Selected(n) Then
                StrCond = StrCond + Left(.List(n), 3) + "','"
            End If
        Next n
        If Len(StrCond) < 2 Then Exit Function
        StrCond = Left(StrCond, Len(StrCond) - 2)
        If StrCond <> "" Then GetstrType = " And " + mtable + "Type In (" + StrCond + ")"
    End With
End Function

Function GroupsOfGroup(ByVal AcOfGrp As String, Optional ByVal mArray As Boolean = False, Optional ByVal mItem As Boolean = False) As Variant
    Dim CodeSelarr() As String, mString As String, n As Integer
    ReDim CodeSelarr(0)
    Set Masrs = New ADODB.Recordset
    Masrs.CursorLocation = adUseClient
    If mItem = False Then
       Masrs.Open "Select Flag,Grp,Code from Master where Flag='G' Order by Grp,Code", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    Else
       Masrs.Open "Select Flag,Grp,Code from ItemMaster where Flag='G' Order by Grp,Code", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    End If
    CollectGrpOf AcOfGrp, CodeSelarr
    Masrs.Close
    Set Masrs = Nothing
    mString = ""
    For n = 0 To UBound(CodeSelarr)
        mString = mString + CodeSelarr(n) + "@"
    Next
    If mArray Then GroupsOfGroup = CodeSelarr Else GroupsOfGroup = mString
'    GroupsOfGroup = mString
End Function

Sub CollectGrpOf(ByVal mGroup As String, ByRef CodeSelarr)
    Dim mBook As Variant, mCode As String
    With Masrs
        .MoveFirst
        .Find "Grp='" + mGroup + "'"
        If .EOF Then Exit Sub
        Do While !Grp = mGroup
            If !Code <> !Grp Then
                ReDim Preserve CodeSelarr(UBound(CodeSelarr) + 1)
                CodeSelarr(UBound(CodeSelarr)) = !Code
                mBook = .Bookmark
                mCode = !Code
                CollectGrpOf mCode, CodeSelarr
                .Bookmark = mBook
            End If
            .MoveNext
            If .EOF = True Then Exit Do
        Loop
    End With
End Sub

Function AcsOfGroup(ByVal AcOfGrp As String, Optional ByVal mArray As Boolean = False, Optional mtable As String = "", Optional mSep As String = "@") As Variant
    Dim CodeSelarr() As String, mString As String, n As Integer
    ReDim CodeSelarr(0)
    If mtable = "" Then mtable = "Master"
    Set Masrs = New ADODB.Recordset
    Masrs.CursorLocation = adUseClient
    Masrs.Open "Select Flag,Code,Grp from " + mtable + " order by Grp,Code", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    CollectAcsOf AcOfGrp, CodeSelarr
    Masrs.Close
    Set Masrs = Nothing
    mString = ""
    For n = 0 To UBound(CodeSelarr)
        mString = mString + CodeSelarr(n) + mSep
    Next
    If mArray Then AcsOfGroup = CodeSelarr Else AcsOfGroup = mString
End Function

Sub CollectAcsOf(ByVal mGroup As String, ByRef CodeSelarr)
    Dim mBook As Variant, mCode As String
    With Masrs
        .MoveFirst
        .Find "Grp='" + mGroup + "'"
        If .EOF Then Exit Sub
        Do While !Grp = mGroup
            If !Code <> !Grp Then
                If !Flag = "L" Then     'And optSch(0) Then
                    ReDim Preserve CodeSelarr(UBound(CodeSelarr) + 1)
                    CodeSelarr(UBound(CodeSelarr)) = !Code
                Else
                    mBook = .Bookmark
                    mCode = !Code
                    CollectAcsOf mCode, CodeSelarr
                    .Bookmark = mBook
                End If
            End If
            .MoveNext
            If .EOF = True Then Exit Do
        Loop
    End With
End Sub

Function ChildGroups(ByVal AcOfGrp As String, Optional ByVal mArray As Boolean = False, Optional ByVal mItem As Boolean = False) As Variant
    Dim CodeSelarr() As String, mString As String, n As Integer
    ReDim CodeSelarr(0)
    Set Masrs = New ADODB.Recordset
    Masrs.CursorLocation = adUseClient
    If mItem = False Then
       Masrs.Open "Select Flag,Code,Grp from Master Where Flag = 'G' Order by Code,Grp ", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    Else
       Masrs.Open "Select Flag,Code,Grp from ItemMaster where flag='G' Order by Grp,Code", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    End If
    CodeSelarr(0) = AcOfGrp
    CollectChildGrp AcOfGrp, CodeSelarr
    Masrs.Close
    Set Masrs = Nothing
    If mArray Then
        ChildGroups = CodeSelarr
    Else
        mString = ""
        For n = 0 To UBound(CodeSelarr)
            If InStr(mString, CodeSelarr(n)) = 0 Then mString = mString + CodeSelarr(n) + "@"
        Next
        ChildGroups = mString
    End If
End Function

Function ParentGroups(ByVal AcOfGrp As String, Optional ByVal mArray As Boolean = False, Optional ByVal mItem As String = "A", Optional ByVal mReverse As Boolean = False) As Variant
    Dim CodeSelarr() As String, mString As String, n As Integer
    ReDim CodeSelarr(0)
    Set Masrs = New ADODB.Recordset
    Masrs.CursorLocation = adUseClient
    If mItem = "A" Then
       Masrs.Open "Select Flag,Code,Grp from Master Where Flag = 'G' Order by Code,Grp ", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    ElseIf mItem = "I" Then
       Masrs.Open "Select Flag,Grp,Code from ItemMaster Where Flag='G' Order By Code,Grp", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    ElseIf mItem = "R" Then ' area
       Masrs.Open "Select Flag,Grp,Code from AreaMaster Order By Code,Grp", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    ElseIf mItem = "S" Then ' area
       Masrs.Open "Select Flag,Grp,Code from Salesman Order By Code,Grp", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    End If
    CollectParentGrp AcOfGrp, CodeSelarr
    Masrs.Close
    Set Masrs = Nothing
    If mArray Then
        ParentGroups = CodeSelarr
    Else
        mString = ""
        If mReverse = False Then
            For n = 0 To UBound(CodeSelarr)
                If CodeSelarr(n) <> "" Then mString = mString + CodeSelarr(n) + "@"
            Next
        Else
            For n = UBound(CodeSelarr) To 0 Step -1
                If CodeSelarr(n) <> "" Then mString = mString + CodeSelarr(n) + "@"
            Next
        End If
        ParentGroups = mString
    End If
End Function

Sub CollectParentGrp(ByVal mGroup As String, ByRef CodeSelarr)
    Dim mBook As Variant, mCode As String
    With Masrs
        .MoveFirst
        .Find "Code='" + mGroup + "'"
        If .EOF Then Exit Sub
        If !Code <> !Grp Then
            ReDim Preserve CodeSelarr(UBound(CodeSelarr) + 1)
            CodeSelarr(UBound(CodeSelarr)) = !Grp
            CollectParentGrp !Grp, CodeSelarr
        End If
    End With
End Sub

Sub CollectChildGrp(ByVal mGroup As String, ByRef CodeSelarr)
    Dim mBook As Variant, mCode As String
    With Masrs
        .MoveFirst
        .Find "Grp='" + mGroup + "'"
        If .EOF Then Exit Sub
        Do While !Grp = mGroup
            If !Code <> !Grp Then
                ReDim Preserve CodeSelarr(UBound(CodeSelarr) + 1)
                CodeSelarr(UBound(CodeSelarr)) = !Code
                mCode = !Code
                mBook = .Bookmark
                CollectChildGrp !Code, CodeSelarr
                .Bookmark = mBook
            End If
            .MoveNext
            If .EOF Then Exit Do
        Loop
    End With
End Sub

Function CategoryTree(ByVal mtable As String, ByVal mCode As String) As String
    Dim mstr As String
    mstr = ""
    Set Masrs = New ADODB.Recordset
    With Masrs
        .CursorLocation = adUseClient
        .Open "Select Code,Grp,Flag from " + mtable + " Order By Code;", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            mstr = mCode + "~"
            Do While True
                .MoveFirst
                .Find "Code='" + mCode + "'"
                If .EOF = True Then Exit Do
                mCode = !Grp
                mstr = mstr + mCode + "~"
                If !Code = !Grp Then Exit Do
            Loop
        End If
        .Close
    End With
    CategoryTree = mstr
    Set Masrs = Nothing
End Function

Sub SelectBranchPara(Optional ByVal mstr As String = "")
    Dim mrs As New ADODB.Recordset
    On Error GoTo mError
    Xmain.gsBrString = ""
    XStd.IamReady "Initializing.."
    mrs.CursorLocation = adUseClient
    mrs.Open "Select * from TfatBranch where CompCode = '" & Xmain.gsCurComp & "' Order by Grp,Code ", Xmain.gsnTfat, adOpenKeyset, adLockOptimistic
    mrs.MoveFirst
    If mstr = "" Then   ' if no branch concept
        mstr = mrs!Code
    End If
    XStd.GetBrString (mstr)
    Xmain.gsCurBranch = mstr          'RMP'
    '
    mrs.Find "Code='" + Xmain.gsCurBranch + "'"
    Xmain.gsBranchLocation = Right(Xmain.gsHwSerial, 3) 'IIf(Trim(mRs!BranchLocation) = "", "000", mRs!BranchLocation)
    Xmain.gsCountry = mrs!aCountry
    Xmain.gsBrName = mrs!Name
    mrs.Close
    '
    mrs.Open "Select * from TfatCountry;", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly, adCmdText
    mrs.Find "Name='" + XStd.UnQuote(Xmain.gsCountry) + "'"
    Xmain.gsCurrency = mrs!CurCode
    Xmain.gsCurrDec = mrs!CurDec
    Xmain.gsPaise = mrs!CurDecName
    Xmain.gsExcCurrency = Xmain.gsCurrency
    Xmain.gsExcCurrRate = 1
    Xmain.gsExcCurrDec = Xmain.gsCurrDec
    mrs.Close
    Set mrs = Nothing
    '
    XStd.WriteLineToFile "NatureSetup.Inf", "13", Xmain.gsCurBranch ' store the last branch worked  ' SDS 23/11/2002
    Xmain.gsnTfat.Execute "Update TfatPass Set LastBranch = '" & Xmain.gsCurBranch & "' where Ids = '" & Xmain.gsUserId & "'  "       'RMP'
    Xmain.ReadAllPara
    Xmain.SetVersionParameters
    SetTfatMenu
    XStd.IamReady
    Exit Sub
mError:
    Resume  ' this could happen when multiple users update the same database
End Sub

Public Function ListSelUnSelAll(ByRef mList As ListBox, ByVal mTag As String) As String
    Dim n As Integer, mVal As Boolean, mIndex As Integer
    mVal = IIf(mTag = "", True, False)
    With mList
        mIndex = .ListIndex
        For n = 0 To .ListCount - 1
            .Selected(n) = mVal
        Next n
        .Refresh
        If mIndex <> -1 Then .ListIndex = mIndex
    End With
    ListSelUnSelAll = IIf(mTag = "", "1", "")
End Function

Public Sub ClearGrid(ByRef mGrid As Object, Optional ClearFixedRowsCols As Boolean)
    Dim cntRow As Integer
    Dim cntCol As Integer
    If ClearFixedRowsCols = True Then
        For cntRow = 0 To mGrid.Rows - 1
            For cntCol = 0 To mGrid.Cols - 1
                mGrid.TextMatrix(cntRow, cntCol) = ""
            Next cntCol
        Next cntRow
    Else
        For cntRow = mGrid.FixedRows To mGrid.Rows - 1
            For cntCol = mGrid.FixedCols To mGrid.Cols - 1
                mGrid.TextMatrix(cntRow, cntCol) = ""
            Next cntCol
        Next cntRow
    End If
End Sub

Public Sub FocusGrid(FormName As Form, mGrid As Object, Optional Enable As Boolean)
    Dim cnt As Integer
    On Error Resume Next
    For cnt = 0 To FormName.Controls.Count - 1
        If FormName.Controls(cnt).Name <> mGrid.Name Then
            FormName.Controls(cnt).TabStop = Enable
        End If
    Next cnt
End Sub

Public Function GetPrefixStyle(ByVal mPrefixStyle As Byte, ByVal mDate As String) As String
    If mPrefixStyle = 0 Then
        GetPrefixStyle = Format(mDate, "yyyy") + Format(mDate, "mm") + Format(mDate, "dd")
    ElseIf mPrefixStyle = 1 Then
        GetPrefixStyle = Format(mDate, "yyyy") + Format(mDate, "mm") + "  "
    Else
        GetPrefixStyle = Format(Xmain.gdtStartDate, "yyyy") & "    "
    End If
End Function

Public Function GetPrefix(ByVal mType As String, ByVal mDate As Date, ByVal mBranch As String) As String
    Dim sDate As String
    Set Masrs = New ADODB.Recordset
    If Trim(mBranch) = "" Then mBranch = Xmain.gsCurBranch
    sDate = Format(mDate, "dd/MM/yyyy")
    With Masrs
        .CursorLocation = adUseClient
        .Open "Select PrefixAuto,PrefixStyle,PrefixConst from DocTypes where Code='" + mType + "' And Branch = '" & mBranch & "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
        If .EOF = False Then
            If !PrefixAuto = 0 Then
                GetPrefix = GetPrefixStyle(!PrefixStyle, sDate)
            Else
                GetPrefix = Trim(!PrefixConst)
            End If
            GetPrefix = XStd.PadR(GetPrefix, 8, " ")
        Else
            GetPrefix = XStd.PadR(GetPrefix, 8, " ")
        End If
        .Close
    End With
    Set Masrs = Nothing
End Function

#If NatureLiteRep <> 1 And NatureLiteMas <> 1 Then
'Public Sub BackUpOptions(LgOut As String)
'    Dim UWork As String
'    UWork = XStd.GetUserRights(XStd.tfatmain.mnuBackup.Caption)
'    ''' if access right is not given exit backup procedure.
'    If Dir(xMain.gsAppPath + "\tfatmain.frm") <> "" Then Exit Sub
'    If Mid(UWork, 1, 1) = "0" Then Exit Sub
'    Dim rsOptions As New ADODB.Recordset
'    Dim rsDur As New ADODB.Recordset
'    Dim Lg As String, Cp As String
'    Dim Dur As Integer, Rm As Integer, mLocation As String, mRetain As Integer
'    Dim LastDate As Date, BkUpDate As Date
'    rsOptions.CursorLocation = adUseClient
'    rsOptions.Open "Select * From TfatBackUp WHERE Code = '999' ", xMain.gsnTfat, adOpenKeyset, adLockOptimistic
'    If rsOptions.RecordCount <> 0 Then
'        Lg = rsOptions!Logout: Cp = rsOptions!Compulsory: Dur = rsOptions!Duration
'        Rm = rsOptions!Reminder: mRetain = rsOptions!Retain:  mLocation = rsOptions!Location
'        rsOptions.Close
'
'        If Cp = "Y" Then    ' take backup without asking
'            If Dur > 1 Then '1 for daily
'                BkUpDate = Format(DateAdd("d", Dur, LastDate), "dd-mm-yyyy")
'            Else
'                BkUpDate = Format(xMain.gsLoginDate, "dd-mm-yyyy")
'            End If
'        Else    ' check reminder & ask whether backup is required
'            If Rm > 1 Then '1 for daily
'                BkUpDate = Format(DateAdd("d", Rm, LastDate), "dd-mm-yyyy")
'            Else
'                BkUpDate = Format(xMain.gsLoginDate, "dd-mm-yyyy")
'            End If
'        End If
'
'        ' backup to be taken while logging in or logging out
'        If LgOut = Lg Then
'            'check for duration
'            rsDur.CursorLocation = adUseClient
'            rsDur.Open "SELECT MAX(DateSaved) FROM TfatBackup WHERE Code = '999'", xMain.gsnTfat, adOpenKeyset, adLockOptimistic
'            If rsDur.RecordCount <> 0 Then
'                LastDate = Format(rsDur(0), "dd-mm-yyyy")
'            End If
'            rsDur.Close
'
'            '  if backup date is current date then take backup
'            If BkUpDate = Format(xMain.gsLoginDate, "dd-mm-yyyy") Then
'                'XStd.PlayGenie
'                If Cp = "Y" Then
'                    XStd.WaitProcess True, "Taking Backup..."
''                    Set frmBackUp.xStd.tfatmain = tfatmain
''                    Set frmBackUp.xMain = XM  'RRR
'                    Load frmBackUp
'                    frmBackUp.Tag = mLocation
'                    frmBackUp.Caption = "Compulsory"
'                    frmBackUp.cmdSave.Value = True
'                    Unload frmBackUp
'                    Set frmBackUp = Nothing
'                    XStd.WaitProcess False
'                Else
'                    XStd.IamReady "Please wait..Loading.."
''                    Set frmBackUp.xStd.tfatmain = tfatmain
''                    Set frmBackUp.xMain = XM  'RRR
'                    Load frmBackUp
'                    frmBackUp.Tag = mLocation
'                    frmBackUp.Caption = ""
'                    'frmBackUp.lblRetain.Caption = mRetain
'                    frmBackUp.Show vbModal
'                    XStd.IamReady
'                End If
'            End If
'        End If
'    End If
'    Set rsOptions = Nothing
'    Set rsDur = Nothing
'End Sub
#End If

Sub CreateAddonTable(ByVal mSub As String)
    Dim FldArr(8) As String, SizeArr(8) As Integer, TypeArr(8) As String, mFile As String
    FldArr(0) = "Branch"
    SizeArr(0) = 6
    TypeArr(0) = "T"
    FldArr(1) = "Type"
    SizeArr(1) = 3
    TypeArr(1) = "T"
    FldArr(2) = "Prefix"
    SizeArr(2) = 8
    TypeArr(2) = "T"
    FldArr(3) = "Srl"
    SizeArr(3) = 15
    TypeArr(3) = "T"
    FldArr(4) = "DocDate"
    SizeArr(4) = 8
    TypeArr(4) = "D"
    FldArr(5) = "F001"
    SizeArr(5) = 10
    TypeArr(5) = "T"
    FldArr(6) = "TouchValue"
    SizeArr(6) = 8
    TypeArr(6) = "D"
    FldArr(7) = "CheckedAddons"
    SizeArr(7) = 100
    TypeArr(7) = "M"
    FldArr(8) = "YearCode"
    SizeArr(8) = 11
    TypeArr(8) = "T"
    mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, "Branch;Type;Prefix;Srl;", "AddOn" + mSub)
End Sub

#If NatureLiteData <> 1 Then
Private Sub AddConstraints(ByRef conn As ADODB.Connection)
    On Error GoTo mErr
    'To add unique constraint to Master, Purchase & Sales tables
    conn.Execute "Alter table [Master] Add constraint IX_MasterCode Unique (Code)"
    conn.Execute "Alter table [ItemMaster] Add constraint IX_ItemMasterCode Unique (Code,Flag)"
    conn.Execute "Alter table [Purchase] Add constraint IX_Purchase Unique (YearCode,Branch,Type,Prefix,Srl)"
    conn.Execute "Alter table [Sales] Add constraint IX_Sales Unique (YearCode,Branch,Type,Prefix,Srl)"
    conn.Execute "Alter table [Ledger] Add constraint IX_Ledger Unique (YearCode,Branch,Type,Prefix,Srl,Sno)"
    conn.Execute "Alter table [Enquiry] Add constraint IX_Enquiry Unique (YearCode,Branch,Type,Prefix,Srl)"
    conn.Execute "Alter table [EnquiryRev] Add constraint IX_EnquiryRev Unique (YearCode,Branch,Type,Prefix,Srl,RevNo)"
    conn.Execute "Alter table [Quote] Add constraint IX_Quote Unique (YearCode,Branch,Type,Prefix,Srl)"
    conn.Execute "Alter table [QuoteRev] Add constraint IX_QuoteRev Unique (YearCode,Branch,Type,Prefix,Srl,RevNo)"
    conn.Execute "Alter table [IndentStk] Add constraint IX_Indent Unique (YearCode,Branch,Type,Prefix,Srl,Sno)"
    conn.Execute "Alter table [Orders] Add constraint IX_Orders Unique (YearCode,Branch,Type,Prefix,Srl)"
    conn.Execute "Alter table [OrdersRev] Add constraint IX_OrdersRev Unique (YearCode,Branch,Type,Prefix,Srl,RevNo)"
    conn.Execute "Alter table [Stock] Add constraint IX_Stock Unique (YearCode,Branch,Type,Prefix,Srl,Sno)"
'    Exit Sub
mErr:
End Sub

Private Sub DropConstraints(ByRef conn As ADODB.Connection)
    On Error Resume Next
    ' To drop constraints of all tables
    ' used in check & upgrade.
    conn.Execute "Alter table [Master] Drop constraint IX_MasterCode"
    conn.Execute "Alter table [Master] Drop constraint IX_MasterName"
    conn.Execute "Alter table [ItemMaster] Drop constraint IX_ItemMasterCode"
    conn.Execute "Alter table [Purchase] Drop constraint IX_Purchase"
    conn.Execute "Alter table [Sales] Drop constraint IX_Sales"
    conn.Execute "Alter table [Ledger] Drop constraint IX_Ledger"
    conn.Execute "Alter table [Enquiry] Drop constraint IX_Enquiry"
    conn.Execute "Alter table [EnquiryRev] Drop constraint IX_EnquiryRev"
    conn.Execute "Alter table [Quote] Drop constraint IX_Quote"
    conn.Execute "Alter table [QuoteRev] Drop constraint IX_QuoteRev"
    conn.Execute "Alter table [IndentStk] Drop constraint IX_Indent"
    conn.Execute "Alter table [Orders] Drop constraint IX_Orders"
    conn.Execute "Alter table [OrdersRev] Drop constraint IX_OrdersRev"
    conn.Execute "Alter table [Stock] Drop constraint IX_Stock"
'    Exit Sub
mErr:
End Sub

Public Sub CreateFields(rsTemp As ADODB.Recordset, TblName As String, mCurBranch As String)
    Dim rsTable As New ADODB.Recordset
    Dim n As Integer, mCnt As Integer, cCode As String, cDt As Date, cScp As String, cBomTyp As Integer, R As Integer
    Dim cBrn As String, cTyp As String, cPfx As String, cSrl As String, cSno As String, cMain As String, m As Integer
    Dim cATyp As String, cAPfx As String, cASrl As String, cFlg As String, cMthyr As String, mSub As String
    Dim FldArr() As String
    Dim SizeArr() As Integer
    Dim TypeArr() As String, mFile As String

    If rsTemp.RecordCount = 0 Then Exit Sub
    Select Case UCase(Trim(TblName))
    Case "ALLOCATIONS"
        With rsTemp
           .Sort = "Flag,Name"
           .MoveFirst
           Do While Not .EOF
              'cBrn = !Branch
              cFlg = !Flag
              cCode = !Name
              Do While !Flag = cFlg And !Name = cCode And Not .EOF
                 If Not .EOF Then .MoveNext
                 If .EOF Then Exit Do
              Loop
              If cFlg = "P" Then
                    ' Create Allocation column
                    On Error Resume Next
                    XStd.IamReady "Please wait..Modifying Data Structure.."
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE Stock ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE Stock ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Stock Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE IndentStk ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE IndentStk ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update IndentStk Set [X" & Trim(cCode) & "]=' '"
                    End If
                    
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE AgreementStk ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE AgreementStk ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update AgreementStk Set [X" & Trim(cCode) & "]=' '"
                    End If
                    
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStk ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStk ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update EnquiryStk Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStkRev ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStkRev ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update EnquiryStkRev Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStk ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStk ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update QuoteStk Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStkRev ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStkRev ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update QuoteStkRev Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStk ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStk ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update OrdersStk Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStkRev ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStkRev ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update OrdersStkRev Set [X" & Trim(cCode) & "]=' '"
                    End If
                    
                    'Niraj
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStk ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStk ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update pInvoiceStk Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStkRev ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStkRev ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update pInvoiceStkRev Set [X" & Trim(cCode) & "]=' '"
                    End If
                    'Niraj
                    
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE Production ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE Production ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Production Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE ItemBom ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE ItemBom ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update ItemBom Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE ItemBom ADD COLUMN [Y" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE ItemBom ADD [Y" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update ItemBom Set [Y" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE ProcessMaterial ADD COLUMN [X" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE ProcessMaterial ADD [X" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update ProcessMaterial Set [X" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE ProcessMaterial ADD COLUMN [Y" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE ProcessMaterial ADD [Y" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update ProcessMaterial Set [Y" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    
                    'HPCR files
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCR ADD COLUMN [Y" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCR ADD [Y" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update HPCR Set [Y" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCRLabour ADD COLUMN [Y" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCRLabour ADD [Y" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update HPCRLabour Set [Y" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCRMaterial ADD COLUMN [Y" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCRMaterial ADD [Y" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update HPCRMaterial Set [Y" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCRTimeLoss ADD COLUMN [Y" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCRTimeLoss ADD [Y" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update HPCRTimeLoss Set [Y" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCRMaterialWaste ADD COLUMN [Y" & Trim(cCode) & "] Text(25)"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE HPCRMaterialWaste ADD [Y" & Trim(cCode) & "] VarChar(25)"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update HPCRMaterialWaste Set [Y" & Trim(cCode) & "]=' '"
                    End If
                    Err.Clear
                    
                    On Error GoTo 0
              End If
              
              If .EOF Then Exit Do
           Loop
        End With
    Case "CHARGES"
        With rsTemp
           .Sort = "Branch,MainType,DocType"
           .MoveFirst
           Do While Not .EOF
              cBrn = !Branch
              cMain = !Maintype
              cTyp = !DocType
              mCnt = 0
              Do While !Branch = cBrn And !Maintype = cMain And !DocType = cTyp And Not .EOF
                 mCnt = mCnt + 1
                 If Not .EOF Then .MoveNext
                 If .EOF Then Exit Do
              Loop
                
                On Error Resume Next
                Dim PurRs As New ADODB.Recordset, mParRs As New ADODB.Recordset, SaleRs As New ADODB.Recordset
                
                mParRs.CursorLocation = adUseClient
                mParRs.Open "Select * from PartyChgs where 1=2", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                SaleRs.CursorLocation = adUseClient
                SaleRs.Open "Select * from Sales where 1=2", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                PurRs.CursorLocation = adUseClient
                PurRs.Open "Select * from Purchase where 1=2", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                
                For n = 1 To mCnt
                    If Not XStd.Exist(mParRs, "Amt" & n) Then
                        mParRs.Close
                        If Xmain.gsAccess Then
                            Xmain.gsDbDbf.Execute "ALTER TABLE PARTYCHGS ADD COLUMN Amt" & n & " Currency"
                        Else
                            Xmain.gsDbDbf.Execute "ALTER TABLE PARTYCHGS ADD Amt" & n & " Money"
                        End If
                        Xmain.gsDbDbf.Execute "UPDATE PARTYCHGS SET Amt" & n & "=0"
                        mParRs.CursorLocation = adUseClient
                        mParRs.Open "Select * from PartyChgs where 1=2", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                    End If
                    If cMain = "SL" Then
                        If Not XStd.Exist(SaleRs, "Amt" & n) Then
                            SaleRs.Close
                            If Xmain.gsAccess Then
                                Xmain.gsDbDbf.Execute "ALTER TABLE SALES ADD COLUMN Amt" & n & " Currency"
                                Xmain.gsDbDbf.Execute "ALTER TABLE SALES ADD COLUMN Val" & n & " Currency"
                            Else
                                Xmain.gsDbDbf.Execute "ALTER TABLE SALES ADD Amt" & n & " Money"
                                Xmain.gsDbDbf.Execute "ALTER TABLE SALES ADD Val" & n & " Money"
                            End If
                            Xmain.gsDbDbf.Execute "Update SALES set Amt" & n & "=0, Val" & n & "=0"
                            SaleRs.CursorLocation = adUseClient
                            SaleRs.Open "Select * from Sales where 1=2", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                        End If
                    Else
                        If Not XStd.Exist(PurRs, "Amt" & n) Then
                            PurRs.Close
                            If Xmain.gsAccess Then
                                Xmain.gsDbDbf.Execute "ALTER TABLE PURCHASE ADD COLUMN Amt" & n & " Currency"
                                Xmain.gsDbDbf.Execute "ALTER TABLE PURCHASE ADD COLUMN Val" & n & " Currency"
                            Else
                                Xmain.gsDbDbf.Execute "ALTER TABLE PURCHASE ADD Amt" & n & " Money"
                                Xmain.gsDbDbf.Execute "ALTER TABLE PURCHASE ADD Val" & n & " Money"
                            End If
                            Xmain.gsDbDbf.Execute "Update Purchase set Amt" & n & "=0, Val" & n & "=0"
                            PurRs.CursorLocation = adUseClient
                            PurRs.Open "Select * from Purchase where 1=2", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                        End If
                    End If
                    
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE AGREEMENT ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE AGREEMENT ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE AGREEMENT ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE AGREEMENT ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Agreement set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE ENQUIRY ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE ENQUIRY ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE ENQUIRY ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE ENQUIRY ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Enquiry set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE ENQUIRYREV ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE ENQUIRYREV ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE ENQUIRYREV ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE ENQUIRYREV ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update EnquiryRev set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE QUOTE ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE QUOTE ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE QUOTE ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE QUOTE ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Quote set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE QUOTEREV ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE QUOTEREV ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE QUOTEREV ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE QUOTEREV ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update QuoteRev set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE ORDERS ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE ORDERS ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE ORDERS ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE ORDERS ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Orders set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    Err.Clear
                
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE ORDERSREV ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE ORDERSREV ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE ORDERSREV ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE ORDERSREV ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update OrdersRev set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    Err.Clear
                    'Niraj
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoice ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoice ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoice ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoice ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update pInvoice set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    Err.Clear
                
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceREV ADD COLUMN Amt" & n & " Currency"
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceREV ADD COLUMN Val" & n & " Currency"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceREV ADD Amt" & n & " Money"
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceREV ADD Val" & n & " Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update pInvoiceRev set Amt" & n & "=0, Val" & n & "=0"
                    End If
                    'Niraj
                    Err.Clear
                Next
                mParRs.Close
                SaleRs.Close
                PurRs.Close
                Set mParRs = Nothing
                Set SaleRs = Nothing
                Set PurRs = Nothing
                On Error GoTo 0
              
              If .EOF Then Exit Do
           Loop
        End With
    Case "ADDCHARGES"
        With rsTemp
           .Sort = "Branch,Type,EffDate"
           .MoveFirst
           Do While Not .EOF
              cBrn = !Branch
              cTyp = !Type
              cDt = !EffDate
              mCnt = 0
              Do While !Branch = cBrn And !Type = cTyp And !EffDate = cDt And Not .EOF
                 mCnt = mCnt + 1
                 If Not .EOF Then .MoveNext
                 If .EOF Then Exit Do
              Loop
                ' Create Additional Charges column
                On Error Resume Next
                For R = 1 To mCnt
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE Stock ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE Stock ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Stock Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE Stock ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE Stock ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Stock Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    '
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE IndentStk ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE IndentStk ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update IndentStk Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE IndentStk ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE IndentStk ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update IndentStk Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    '
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE AgreementStk ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE AgreementStk ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update AgreementStk Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE AgreementStk ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE AgreementStk ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update AgreementStk Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    ''
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStk ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStk ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update EnquiryStk Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStk ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStk ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update EnquiryStk Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    ''
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStkRev ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStkRev ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update EnquiryStkRev Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStkRev ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE EnquiryStkRev ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update EnquiryStkRev Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    ''
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStk ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStk ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update QuoteStk Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStk ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStk ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update QuoteStk Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    ''
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStkRev ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStkRev ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update QuoteStkRev Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStkRev ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE QuoteStkRev ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update QuoteStkRev Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStk ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStk ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update OrdersStk Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStk ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStk ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update OrdersStk Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    ''
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStkRev ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStkRev ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update OrdersStkRev Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStkRev ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE OrdersStkRev ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update OrdersStkRev Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    '
                    Err.Clear
                    'Niraj
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStk ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStk ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update pInvoiceStk Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStk ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStk ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update pInvoiceStk Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    ''
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStkRev ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStkRev ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update pInvoiceStkRev Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStkRev ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE pInvoiceStkRev ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update pInvoiceStkRev Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                    'Niraj
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE Production ADD COLUMN [ChgPer" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE Production ADD [ChgPer" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Production Set [ChgPer" & Trim(Str(R)) & "]=0"
                    End If
                    Err.Clear
                    If Xmain.gsAccess Then
                        Xmain.gsDbDbf.Execute "ALTER TABLE Production ADD COLUMN [ChgAmt" & Trim(Str(R)) & "] Single"
                    Else
                        Xmain.gsDbDbf.Execute "ALTER TABLE Production ADD [ChgAmt" & Trim(Str(R)) & "] Money"
                    End If
                    If Err.Number = 0 Then
                        Xmain.gsDbDbf.Execute "Update Production Set [ChgAmt" & Trim(Str(R)) & "]=0"
                    End If
                Next
                Err.Clear
                On Error GoTo 0
              If .EOF Then Exit Do
           Loop
        End With
    Case "ADDONS"
        With rsTemp
            .Sort = "Branch,SubType"
            .MoveFirst
            Do While Not .EOF
               'Master Addons
               cBrn = !Branch
               If Left(!SubType, 1) = "@" Then
                   'Master Addons
                    mSub = !SubType
                    ReDim FldArr(0)
                    ReDim TypeArr(0)
                    ReDim SizeArr(0)
                    FldArr(0) = "Code"
                    SizeArr(0) = 35
                    TypeArr(0) = "T"
                    mFile = ""
                    m = 1
                    Do While !Branch = cBrn And !SubType = mSub And Not .EOF
                      If mFile = "" Then
                          mFile = !Fld
                          ReDim Preserve FldArr(m)
                          FldArr(m) = !Fld
                          ReDim Preserve TypeArr(m)
                          TypeArr(m) = "T"
                          ReDim Preserve SizeArr(m)
                          SizeArr(m) = !fldSize
                          m = m + 1
                       End If
                       If Not .EOF Then .MoveNext
                       If .EOF Then Exit Do
                       If !Fld <> mFile Then mFile = ""
                    Loop
                    '========
                      mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub)
                      If mSub = "@G" Then
                          Dim TypeRs As New ADODB.Recordset
                          TypeRs.CursorLocation = adUseClient
                          TypeRs.Open "Select * from DocTypes Where Branch='" + mCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
                          TypeRs.MoveFirst
                          Do While Not TypeRs.EOF
                              If Left(TypeRs!Code, 1) = "%" And Right(TypeRs!Code, 2) <> TypeRs!Maintype Then
                                  mSub = TypeRs!SubType
                                  mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub)
                              End If
                              TypeRs.MoveNext
                          Loop
                          '
                          TypeRs.MoveFirst
                          Do While Not TypeRs.EOF
                              If Left(TypeRs!Code, 1) = "%" And Right(TypeRs!Code, 2) <> TypeRs!Maintype Then
                                 If InStr("EP OP QP ES OS QS PI SG PG WO ", UCase(Trim(TypeRs!SubType)) + " ") > 0 Then
                                    mSub = TypeRs!SubType
                                    mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub + "Rev")
                                 End If
                              End If
                              TypeRs.MoveNext
                          Loop
                          '
                          mSub = "@A"
                          mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub)
                          mSub = "@S"
                          mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub)
                          mSub = "@P"
                          mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub)
                          mSub = "@D"
                          mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub)
                          mSub = "@C"
                          mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub)
                          mSub = "@F"
                          mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" + mSub)
                          TypeRs.Close
                          Set TypeRs = Nothing
                      End If
                      If (mSub = "@P" Or mSub = "@D") Then
                          Dim rsProd As New ADODB.Recordset, sSub As String * 2
                          sSub = IIf(mSub = "@P", "@D", "@P")
                          mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, , "AddOn" & sSub & "")
                      End If
                    '==========
               Else
                    'Transaction Addons
                    mSub = !SubType
                    ReDim FldArr(4)
                    ReDim TypeArr(4)
                    ReDim SizeArr(4)
                    FldArr(0) = "Type"
                    SizeArr(0) = 3
                    TypeArr(0) = "T"
                    FldArr(1) = "Prefix"
                    SizeArr(1) = 8
                    TypeArr(1) = "T"
                    FldArr(2) = "Srl"
                    SizeArr(2) = 15
                    TypeArr(2) = "T"
                    FldArr(3) = "DocDate"
                    SizeArr(3) = 8
                    TypeArr(3) = "D"
                    FldArr(4) = "YearCode"
                    SizeArr(4) = 11
                    TypeArr(4) = "D"
                    '==========
                    mFile = ""
                    m = 1
                    Do While !Branch = cBrn And !SubType = mSub And Not .EOF
                      If mFile = "" Then
                          mFile = !Fld
                          ReDim Preserve FldArr(m)
                          FldArr(m) = !Fld
                          ReDim Preserve TypeArr(m)
                          TypeArr(m) = "T"    'IIf(IsNull(!FldType), "T", !FldType)
                          ReDim Preserve SizeArr(m)
                          SizeArr(m) = !fldSize
                          m = m + 1
                       End If
                       If Not .EOF Then .MoveNext
                       If .EOF Then Exit Do
                       If !Fld <> mFile Then mFile = ""
                    Loop
                    mFile = XStd.TempDbf(Xmain.gsDbDbf, FldArr, TypeArr, SizeArr, "Type;Prefix;Srl;", "AddOn" + mSub)
                    '==========
               End If
               If .EOF Then Exit Do
            Loop
        End With
End Select
End Sub
#End If

Public Function AutoAlias(ByVal sGroupName As String, ByVal sName As String) As String
    Dim rsMas As New ADODB.Recordset
    Dim mPrefix As String, mCount As Long, mLen As Integer, mPos As Integer
    rsMas.CursorLocation = adUseClient
    '
    If Xmain.gpAliasStyle = 1 Then 'group code prefix
        rsMas.Open "SELECT AliasPrefix FROM Master WHERE Name='" & sGroupName & "' AND Flag='G'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If rsMas.RecordCount <> 0 Then mPrefix = rsMas!AliasPrefix
        rsMas.Close
    ElseIf Xmain.gpAliasStyle = 2 Then ' initial of the name
        If sName <> "" Then
            mPrefix = Left(sName, 1)
            mPos = 1
            Do While Len(sName) > mPos 'Then
                If InStr(mPos, sName, " ") <> 0 Then
                    mPrefix = mPrefix & Mid(sName, InStr(mPos, sName, " ") + 1, 1)
                    mPos = InStr(mPos, sName, " ") + 1
                Else
                    Exit Do
                End If
            Loop
        End If
    Else    ' first initial of name and number.
        If sName <> "" Then mPrefix = Left(sName, 1)
    End If
    '
    mPrefix = Trim(mPrefix)
    mLen = Len(mPrefix)
    If mLen = 0 Then
''        rsMas.Open "SELECT MAX(CAST(SHORTNAME AS INT)) as Nos FROM Master WHERE LEFT(ShortName,1)='0' AND Branch='" & mCurBranch & "' ORDER BY ShortName", xMain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        rsMas.Open "SELECT COUNT(*) as Nos FROM Master WHERE LEFT(ShortName,1)='0'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    Else
''        rsMas.Open "SELECT MAX(CAST(SUBSTRING(SHORTNAME," & mLen + 1 & ", LEN(SHORTNAME)) AS INT)) as Nos FROM Master WHERE LEFT(ShortName," & mLen & ") ='" & mPrefix & "' AND Branch='" & mCurBranch & "'", xMain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        rsMas.Open "SELECT COUNT(*) as Nos FROM Master WHERE LEFT(ShortName," & mLen & ") ='" & mPrefix & "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    End If
    If rsMas.RecordCount <> 0 And Not IsNull(rsMas!Nos) Then mCount = rsMas!Nos
    '
    If Xmain.gpAliasStyle = 2 And IsNull(rsMas!Nos) = True Then
        AutoAlias = mPrefix
    Else
        AutoAlias = mPrefix & XStd.IncrOne(mCount, 4)
    End If
    '
    rsMas.Close
    Set rsMas = Nothing
End Function

#If NatureLiteData <> 1 Then
Public Sub CreateDataTransferDir()
    'Create Data Transfer Dir
    If Dir(Xmain.gsAppPath + "\DataTransfer", vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer"
    End If
    'Create Export/Import Dir
    If Dir(Xmain.gsAppPath + "\DataTransfer\Export", vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Export"
    End If
    If Dir(Xmain.gsAppPath + "\DataTransfer\Import", vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Import"
    End If
    ' Create User directory
    If Dir(Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsUserId, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsUserId
    End If
    If Dir(Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsUserId, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsUserId
    End If
    'Create Company Dir
    If Dir(Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsCurComp, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsCurComp
    End If
    If Dir(Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsCurComp, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsCurComp
    End If
    'Create Period Dir
    If Dir(Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod
    End If
    If Dir(Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod
    End If
    
    'Create Branch Dir
    If Dir(Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod + "\" & Xmain.gsCurBranch, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod + "\" & Xmain.gsCurBranch
    End If
    If Dir(Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod + "\" & Xmain.gsCurBranch, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod + "\" & Xmain.gsCurBranch
    End If
    
    ' Create User directory
    If Dir(Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod + "\" + Xmain.gsCurBranch + "\" + Xmain.gsUserId, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Export\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod + "\" + Xmain.gsCurBranch + "\" + Xmain.gsUserId
    End If
    If Dir(Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod + "\" + Xmain.gsCurBranch + "\" + Xmain.gsUserId, vbDirectory) = "" Then
        MkDir Xmain.gsAppPath + "\DataTransfer\Import\" + Xmain.gsCurComp + "\" + Xmain.gsPeriod + "\" + Xmain.gsCurBranch + "\" + Xmain.gsUserId
    End If
End Sub
#End If

Public Sub UpdateDoctypes(ByVal sType As String, ByVal sPrefix As String, ByVal sSrl As String, ByVal mDate As Date, mCurBranch As String, Optional ByVal mTouch As Currency = 0)
    Dim sStr As String
    If mTouch = 0 Then mTouch = XStd.GetDateTimeValue
    sStr = "Update DocTypes Set LastSerial='" + sSrl + "',LastPrefix='" + sPrefix + "',LastDate=" & XStd.MMddYY(mDate) & ",NoOfEntries=NoOfEntries+1,TouchValue=" & mTouch
    sStr = sStr & " WHERE Code='" & sType & "' And Branch='" & mCurBranch & "'"
    Xmain.gsDbDbf.Execute sStr
End Sub

Function CountGridRows(mGrid As Object, Optional ByVal mcol As Integer = "0") As Integer
    Dim n As Integer, countr As Integer
    countr = 0
    With mGrid
        For n = .FixedRows To .Rows - 1
            If .TextMatrix(n, mcol) <> "" Then
                countr = countr + 1
            Else
            End If
        Next n
    End With
    CountGridRows = countr
End Function

Function GroupOfAccount(ByVal mCode As String) As String
    Dim mrs As New ADODB.Recordset
    mrs.CursorLocation = adUseClient
    mrs.Open "Select Code,Grp from Master where Code='" + mCode + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    If mrs.EOF = False Then GroupOfAccount = mrs!Grp
    mrs.Close
    Set mrs = Nothing
End Function

#If NatureLiteData <> 1 Then
' Create a blank database for the company.
Public Sub CreateCompanyDB(ByVal sComp As String)
    Dim Cmpfld As ADODB.Field, CmpRs As New ADODB.Recordset
    Dim Cmprs1 As New ADODB.Recordset, mDbf As String, msql As String
    Dim mOk As Boolean, mFld As String, mnewfld As String, mBrRs As New ADODB.Recordset, mBranch As String * 6
    Dim OpRs As New ADODB.Recordset, rs2 As New ADODB.Recordset, rs4 As New ADODB.Recordset
    Dim mSt As Variant, mLast As Variant, gsType As String, n As Integer, m As Integer
    Dim mPeriod As String, mInc As Integer, mAccPeriod As String
    Dim FldArr() As String, SizeArr() As Integer, TypeArr() As String, mFile As String
    '
    XStd.IamReady "Creating Company Database.."
    If Xmain.gsDbDbf.State = adStateOpen Then Xmain.gsDbDbf.Close
    mFile = Xmain.gsFileName & sComp & ""
    If Xmain.gsAccess Then
        ' remove any existing database found
        If Dir(Xmain.gsMainPath + mFile + ".mdb", vbNormal) <> "" Then
            Kill Xmain.gsMainPath + mFile + ".mdb"
        End If
        FileCopy Xmain.gsAppPath + "\NatureData.mdb", Xmain.gsMainPath + mFile + ".mdb"
        '
        Xmain.gsDbDbf.CursorLocation = adUseServer
        Xmain.gsDataDbf = "[" + Xmain.gsMainPath + mFile + "]"
        Xmain.gsDbDbf.Provider = "Microsoft.Jet.OLEDB.4.0;Persist Security Info=False;Data Source = " & Mid(Xmain.gsDataDbf, 2, Len(Xmain.gsDataDbf) - 2) & ".mdb;Jet OLEDB:Database Password=Uma;"
        Xmain.gsDbDbf.CommandTimeout = 0
        Xmain.gsDbDbf.ConnectionTimeout = 0
        Xmain.gsDbDbf.Open
    Else
        msql = "CREATE DATABASE " & mFile & " ON (Name=" & mFile & ", Filename='"
        msql = msql & Xmain.gsDatapath & "\" & mFile & ".mdf',Filegrowth=1)"
        Xmain.gsnTfat.Execute msql
    
        Xmain.gsDbDbf.CursorLocation = adUseServer
        Xmain.gsDbDbf.ConnectionString = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;Initial Catalog=" & Xmain.gsFileName & sComp & ";Data Source=" & Xmain.gsServer
        Xmain.gsDbDbf.ConnectionTimeout = 0
        Xmain.gsDbDbf.CommandTimeout = 0
        Xmain.gsDbDbf.Open
    End If
    '
    CmpRs.CursorLocation = adUseClient
    CmpRs.Open "Select * from TfatDbf", Xmain.gsDbSet, adOpenKeyset, adLockReadOnly
    Do While Not CmpRs.EOF
        If UCase(CmpRs("DBName")) = "DBDATA" Then
            If Xmain.gsAccess = True Then
               msql = "Create Table [" & CmpRs!Fle & "] ("
            Else
               msql = "Create Table " & CmpRs!Fle & "("
            End If
        End If
        Cmprs1.CursorLocation = adUseClient
        ''by tapan
        ''If xMain.gsAccess Then
            Cmprs1.Open "Select * from tfatflds where UCase([fle]) = '" & UCase(Trim(CmpRs!Fle)) & "'", Xmain.gsDbSet, adOpenKeyset, adLockReadOnly
        ''Else
        ''    Cmprs1.Open "Select * from tfatflds where Upper([fle]) = '" & UCase(Trim(CmpRs!Fle)) & "'", xMain.gsDbSet, adOpenKeyset, adLockReadOnly
        ''End If
        ''by tapan
        mOk = False
        Do While Not Cmprs1.EOF
            If Xmain.gsAccess Then
                Select Case Cmprs1!FType
                    Case "T"
                        gsType = "Text"
                    Case "M"
                        gsType = "Memo"
                    Case "C"
                        gsType = "Currency"
                    Case "S"
                        gsType = "Single"
                    Case "N"
                        gsType = "Long"
                    Case "B"
                        gsType = "Byte"
                    Case "I"
                        gsType = "Integer"
                    Case "D"
                        gsType = "Date"
                    Case "L"
                        gsType = "Logical"
                End Select
                If Cmprs1!FType = "T" And Cmprs1!NotZero Then
                    msql = msql & "[" & Trim(Cmprs1!Fld) & "] " & gsType & "(" & Cmprs1!fldSize & ") Not Null ,"
                ElseIf Cmprs1!FType = "T" Then
                    msql = msql & "[" & Trim(Cmprs1!Fld) & "] " & gsType & "(" & Cmprs1!fldSize & ") ,"
                Else
                    msql = msql & "[" & Trim(Cmprs1!Fld) & "] " & gsType & ","
                End If
            Else    ' SQL Server
                Select Case Cmprs1!FType
                    Case "A"    ' Auto Increment
                        gsType = "int IDENTITY"
                    Case "B"    ' Byte
                        gsType = "TinyInt"
                    Case "I"    ' Integer
                        gsType = "SmallInt"
                    Case "C"    ' Currency
                        gsType = "Money"
                    Case "D"    ' Date
                        gsType = "DateTime"
                    Case "S"    ' Double
                        gsType = "Float"
                    Case "F"    ' Fixed length string
                        gsType = "Char"
                    Case "T"    ' Variable Length string
                        gsType = "VarChar"
                    Case "M"    ' Memo
                        gsType = "Text"
                    Case "L"    ' Boolean
                        gsType = "Bit"
                    Case "N"    ' Long
                        gsType = "Int"
                    Case "R"    ' Single (Not Used)
                        gsType = "Real"
                    Case Else
                        gsType = "VarChar"
                End Select
                Select Case Cmprs1!FType
                    Case "T", "F"
                        If Cmprs1!NotZero = True Then
                            msql = msql & "[" & Trim(Cmprs1!Fld) & "] " & gsType & "(" & Cmprs1!fldSize & ") constraint [not] null,"
                        Else
                            msql = msql & "[" & Trim(Cmprs1!Fld) & "] " & gsType & "(" & Cmprs1!fldSize & "),"
                        End If
                    Case Else
                        If Cmprs1!NotZero = True Then
                            msql = msql & "[" & Trim(Cmprs1!Fld) & "] " & gsType & " constraint [not] null,"
                        Else
                            msql = msql & "[" & Trim(Cmprs1!Fld) & "] " & gsType & ","
                        End If
                    End Select
            End If
            Cmprs1.MoveNext
            mOk = True
        Loop
        Cmprs1.Close
        If mOk Then
            msql = Left(msql, Len(Trim(msql)) - 1) & ")"
            If UCase(CmpRs("DBName")) = "DBDATA" Then
                On Error Resume Next
                Xmain.gsDbDbf.Execute "DROP TABLE [" & CmpRs!Fle & "]"
                Xmain.gsDbDbf.Execute msql
                On Error GoTo 0
                If InStr("ENQUIRY ENQUIRYSTK QUOTE QUOTESTK ORDERS ORDERSSTK PINVOICE PINVOICESTK BUDGETS WORKORDER WORKORDERSTK ", UCase(Trim(CmpRs!Fle)) + " ") > 0 Then
                    On Error Resume Next
                    Xmain.gsDbDbf.Execute "DROP TABLE " & Trim(CmpRs!Fle) & "Rev"
                    On Error GoTo 0
                    Xmain.gsDbDbf.Execute Replace(UCase(msql), UCase(Trim(CmpRs!Fle)), Trim(CmpRs!Fle) & "Rev")
                End If
            End If
        End If
        CmpRs.MoveNext
    Loop

    'To add unique constraint to Master, Purchase & Sales tables
    Xmain.gsDbDbf.Execute "Alter table [Master] Add constraint IX_MasterCode Unique (Code) "
'    xMain.gsDbDbf.Execute "Alter table [Master] Add constraint IX_MasterName Unique (Flag,Name) "
    Xmain.gsDbDbf.Execute "Alter table [ItemMaster] Add constraint IX_ItemMasterCode Unique (Code,Flag) "
    Xmain.gsDbDbf.Execute "Alter table [Purchase] Add constraint IX_Purchase Unique (YearCode,Branch,Type,Prefix,Srl) "
    Xmain.gsDbDbf.Execute "Alter table [Sales] Add constraint IX_Sales Unique (YearCode,Branch,Type,Prefix,Srl) "
    Xmain.gsDbDbf.Execute "Alter table [Ledger] Add constraint IX_Ledger Unique (YearCode,Branch,Type,Prefix,Srl,Sno) "
    Xmain.gsDbDbf.Execute "Alter table [Enquiry] Add constraint IX_Enquiry Unique (YearCode,Branch,Type,Prefix,Srl) "
    Xmain.gsDbDbf.Execute "Alter table [EnquiryRev] Add constraint IX_EnquiryRev Unique (YearCode,Branch,Type,Prefix,Srl,RevNo) "
    Xmain.gsDbDbf.Execute "Alter table [Quote] Add constraint IX_Quote Unique (YearCode,Branch,Type,Prefix,Srl) "
    Xmain.gsDbDbf.Execute "Alter table [QuoteRev] Add constraint IX_QuoteRev Unique (YearCode,Branch,Type,Prefix,Srl,RevNo) "
    Xmain.gsDbDbf.Execute "Alter table [IndentStk] Add constraint IX_Indent Unique (YearCode,Branch,Type,Prefix,Srl,Sno) "
    Xmain.gsDbDbf.Execute "Alter table [Orders] Add constraint IX_Orders Unique (YearCode,Branch,Type,Prefix,Srl) "
    Xmain.gsDbDbf.Execute "Alter table [OrdersRev] Add constraint IX_OrdersRev Unique (YearCode,Branch,Type,Prefix,Srl,RevNo) "
    Xmain.gsDbDbf.Execute "Alter table [Stock] Add constraint IX_Stock Unique (YearCode,Branch,Type,Prefix,Srl,Sno) "
    '
    XStd.WaitProcess False, "Creating Addons File..."
    XStd.AddonTables Xmain.gsDbDbf
    mBranch = Xmain.gsCurBranch
    Xmain.gsCurBranch = "Nature"
    rs2.CursorLocation = adUseClient
    rs2.Open "Select * from TfatGrps", Xmain.gsDbSet, adOpenKeyset, adLockReadOnly
    On Error GoTo mErr
    '
    Xmain.gsDbDbf.BeginTrans    ' Start entering default records.
    rs4.CursorLocation = adUseClient
    rs4.Open "Master", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    rs2.MoveFirst
    Do While Not rs2.EOF
        rs4.AddNew
        XStd.ReplFields rs4, Xmain.gsCurBranch
        rs4!Flag = rs2!Flag
        rs4!Grp = rs2!Grp
        rs4!Code = rs2!Code
        rs4!Name = rs2!Name
        rs4!ShortName = rs2!ShortName
        rs4!AcType = rs2!AcType
        rs4!BaseGr = rs2!BaseGr
        rs4!Hide = rs2!Hide
        rs4!Sch = rs2!Sch
        rs4!DisplayOrder = rs2!DisplayOrder
        rs4.Update
        rs2.MoveNext
    Loop
    rs2.Close
    rs4.Close
    '
    Xmain.gsDbDbf.CommitTrans
    On Error GoTo 0
    '
    CmpRs.Close
    Set Cmpfld = Nothing
    Set CmpRs = Nothing
    Set Cmprs1 = Nothing
    Xmain.gsDbDbf.Close
    XStd.IamReady
    ' create default ho branch.
    XStd.CreateBranchData "HEADOF"
    Exit Sub
mErr:
    Screen.MousePointer = vbNormal
    Xmain.gsDbDbf.RollbackTrans
End Sub
#End If

#If NatureLiteData <> 1 Then
Public Sub ChangeTaxDetail(ToTable As ADODB.Recordset, ByVal mCurBranch As String, ByVal mChlnNumber As String, mArrFld As Variant, mArrVal As Variant)
    Dim A As Integer
    ToTable.Filter = "YearCode='" + Mid(mChlnNumber, 1, 11) + "' And Branch='" + mCurBranch + "' And Type='" + Mid(mChlnNumber, 12, 3) + "' And Prefix='" + Mid(mChlnNumber, 15, 8) + "' And Srl='" + Mid(mChlnNumber, 28) + "' And Sno='" + Mid(mChlnNumber, 23, 5) + "'"
    If ToTable.RecordCount > 0 Then
       For A = 1 To UBound(mArrFld)
           ToTable.Fields(mArrFld(A)) = mArrVal(A)
       Next
       ToTable.Update
    End If
    ToTable.Filter = ""
End Sub
#End If

' returns associated type.
Public Function FindType(ByVal sSubtype As String, ByVal sType As String, ByVal sBranch As String)
    Dim rsType As ADODB.Recordset
    Set rsType = New ADODB.Recordset
    rsType.CursorLocation = adUseClient
    With rsType
        .Open "SELECT Code FROM Doctypes WHERE Code='" & sType & "' AND SubType='" & sSubtype & "' AND Branch='" & sBranch & "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If Not .EOF Then
            FindType = !Code
        Else
            FindType = sType
        End If
        .Close
    End With
    Set rsType = Nothing
End Function

#If NatureLiteData <> 1 Then
Public Function UpDateAnnexExcise(ByVal mYrTyPxSl As String, ByVal mBranch As String, ByVal mDate As Date, Optional ByVal mDelete As Boolean = False, Optional ByVal mTouch As Currency = 0)
    If mTouch = 0 Then mTouch = XStd.GetDateTimeValue
    If mDelete = False Then
        Xmain.gsDbDbf.Execute "Update AnnexReco Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',ExcisePosted = 1,TouchValue = " & mTouch & " Where Branch='" + mBranch + "' And Reference='" + mYrTyPxSl + "' And RAnnexType = '' And RAnnexNumber = ''"
        Xmain.gsDbDbf.Execute "Update Purchase Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',ExciseSubContract = 0,TouchValue = " & mTouch & " Where Branch='" + mBranch + "' And Type='" + Mid(mYrTyPxSl, 12, 3) + "' And Prefix='" + Mid(mYrTyPxSl, 15, 8) + "' And Srl='" + Mid(mYrTyPxSl, 23) + "' And YearCode='" & Left(mYrTyPxSl, 11) & "'"
        Xmain.gsDbDbf.Execute "Update Ledger Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',Authorise = 'A'+SubString(Authorise,2,2), DocDate = '" & mDate & "',TouchValue = " & mTouch & " Where Branch='" + mBranch + "' And Type='" + Mid(mYrTyPxSl, 12, 3) + "' And Prefix='" + Mid(mYrTyPxSl, 15, 8) + "' And Srl='" + Mid(mYrTyPxSl, 23) + "' And YearCode='" & Left(mYrTyPxSl, 11) & "'"
        Xmain.gsDbDbf.Execute "Update StockExcise Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',IsNotExcise = 0, ExcDate = '" & mDate & "',TouchValue = " & mTouch & " Where Branch='" + mBranch + "' And Type='" + Mid(mYrTyPxSl, 12, 3) + "' And Prefix='" + Mid(mYrTyPxSl, 15, 8) + "' And Srl='" + Mid(mYrTyPxSl, 23) + "' And YearCode='" & Left(mYrTyPxSl, 11) & "'"
    Else
        Xmain.gsDbDbf.Execute "Update AnnexReco Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',ExcisePosted = 0,TouchValue = " & mTouch & " Where Branch='" + mBranch + "' And Reference='" + mYrTyPxSl + "' And RAnnexType = '' And RAnnexNumber = ''"
        Xmain.gsDbDbf.Execute "Update Purchase Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',ExciseSubContract = 1,TouchValue = " & mTouch & " Where Branch='" + mBranch + "' And Type='" + Mid(mYrTyPxSl, 12, 3) + "' And Prefix='" + Mid(mYrTyPxSl, 15, 8) + "' And Srl='" + Mid(mYrTyPxSl, 23) + "' And YearCode='" & Left(mYrTyPxSl, 11) & "'"
        Xmain.gsDbDbf.Execute "Update Ledger Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',Authorise = 'N'+SubString(Authorise,2,2), DocDate = '" & mDate & "',TouchValue = " & mTouch & " Where Branch='" + mBranch + "' And Type='" + Mid(mYrTyPxSl, 12, 3) + "' And Prefix='" + Mid(mYrTyPxSl, 15, 8) + "' And Srl='" + Mid(mYrTyPxSl, 23) + "' And YearCode='" & Left(mYrTyPxSl, 11) & "'"
        Xmain.gsDbDbf.Execute "Update StockExcise Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',IsNotExcise = 1, ExcDate = '" & mDate & "',TouchValue = " & mTouch & " Where Branch='" + mBranch + "' And Type='" + Mid(mYrTyPxSl, 12, 3) + "' And Prefix='" + Mid(mYrTyPxSl, 15, 8) + "' And Srl='" + Mid(mYrTyPxSl, 23) + "' And YearCode='" & Left(mYrTyPxSl, 11) & "'"
    End If
End Function
#End If

#If NatureLiteData <> 1 Then
Sub SetMainMenuTree()
   Dim n As Integer, bEnabled As Boolean
   On Error Resume Next
   With XStd.tfatmain
        If Xmain.gsCurComp = "" Or Xmain.gsPeriod = "" Or Xmain.gsUserId = "" Then
            bEnabled = False
        Else
            bEnabled = True
        End If
        .treeMenu.Nodes("VIEW").Enabled = bEnabled
        .treeMenu.Nodes("LOGOUT").Enabled = bEnabled
        .treeMenu.Nodes("SETUP").Enabled = bEnabled
        .treeMenu.Nodes("TRANSACTIONS").Enabled = bEnabled
        .treeMenu.Nodes("REPORTS").Enabled = bEnabled
        .treeMenu.Nodes("MIS").Enabled = bEnabled
        .treeMenu.Nodes("MIS").Enabled = bEnabled
        .treeMenu.Nodes("UTILITIES").Enabled = bEnabled
        .treeMenu.Nodes("WORKINGRULES").Enabled = bEnabled
        .treeMenu.Nodes("DATAHEALTH").Enabled = bEnabled
        .treeMenu.Nodes("BACKUPADMIN").Enabled = bEnabled
        .treeMenu.Nodes("CHECKUPGRADE").Enabled = bEnabled
        .treeMenu.Nodes("USERSHIERARCHY").Enabled = bEnabled
        .treeMenu.Nodes("SELECTCOMP").Enabled = bEnabled
        .treeMenu.Nodes("SELECTBRANCH").Enabled = bEnabled
        .treeMenu.Nodes("FINAL A/CS").Enabled = bEnabled
        If Xmain.gsUserId = "" Then
            .treeMenu.Nodes("SELECTCOMP").Enabled = False
        End If
    End With
End Sub

Public Sub SetTfatMenuTree()
    On Error Resume Next    ' some of the menu control down, may generate error
    With XStd.tfatmain
        .treeMenu.Nodes("SELECTBRANCH").Visible = IIf(Mid(Xmain.gsHwSerial, 5, 1) = "B", True, False)
        .treeMenu.Nodes("TDSMASTER").Visible = Xmain.gpTDSApplicable ' tds Master
        .treeMenu.Nodes("TDSCHALLANS").Visible = Xmain.gpTDSApplicable ' tds Challan
        .treeMenu.Nodes("TDSCERT").Visible = Xmain.gpTDSApplicable ' tds Certificate
        .treeMenu.Nodes("").Visible = Xmain.gpEnqP
        .treeMenu.Nodes("SALESTAXMASTER").Visible = Xmain.gpTaxS Or Xmain.gpMulTaxS
        .treeMenu.Nodes("PURCHTAXMASTER").Visible = Xmain.gpTaxP Or Xmain.gpMulTaxP
        .treeMenu.Nodes("").Visible
        .treeMenu.Nodes("").Visible
        .treeMenu.Nodes("").Visible
        '
        .treeMenu.Nodes("").Visible
        .treeMenu.Nodes("").Visible
        .treeMenu.Nodes("BATCHOPEN").Visible = Xmain.gpBatch
        .treeMenu.Nodes("").Visible = Xmain.gpScheme
        .treeMenu.Nodes("EXCISETARIFF").Visible = Xmain.gpExcise
        .treeMenu.Nodes("ITEMBOM").Visible = Xmain.gpMfg
        '
        .treeMenu.Nodes("EXCISEREGISTER").Visible = Xmain.gpExcise
        .treeMenu.Nodes("ITEMBOM").Visible = Xmain.gpMfg
        .treeMenu.Nodes("BATCHOPEN").Visible = Xmain.gpBatch
        .treeMenu.Nodes("").Visible
        '
        .treeMenu.Nodes("SALESTAXMASTER").Visible = Xmain.gpTaxS Or Xmain.gpMulTaxS
        .treeMenu.Nodes("PURCHTAXMASTER").Visible = Xmain.gpTaxP Or Xmain.gpMulTaxP
        ' TDS Forms.
        .treeMenu.Nodes("TAXMASTER").Visible = Xmain.gpTDSApplicable
        .treeMenu.Nodes("SALESTAXMASTER").Visible = Xmain.gpTDSApplicable
        .treeMenu.Nodes("PURCHTAXMASTER").Visible = Xmain.gpTDSApplicable
        '
        If (Not Xmain.gpEnqP) And (Not Xmain.gpEnqS) And (Not Xmain.gpQtnS) And (Not Xmain.gpQtnP) Then
            .treeMenu.Nodes("ENQQTNREPORTS").Visible = False
        Else
            If Not Xmain.gpIndents Then
                .treeMenu.Nodes("INDENTREPORTS").Visible = False
            End If
            If (Not Xmain.gpEnqP) And (Not Xmain.gpEnqS) Then
                'tfatmain.mnuEnq(1).Visible = False
                .treeMenu.Nodes("ENQREPORTS").Visible = False
            End If
            If (Not Xmain.gpQtnP) And (Not Xmain.gpQtnS) Then
                'tfatmain.mnuEnq(2).Visible = False
                .treeMenu.Nodes("").Visible = False
            End If
        End If
        If (Not Xmain.gpOrdP) And (Not Xmain.gpOrdS) Then
            .treeMenu.Nodes("").Visible = False
        End If
        .StatusMain.Panels(4).Text = Trim(Xmain.gsExcCurrency) & " - " & Trim(Str(Xmain.gsExcCurrRate))
        .StatusMain.Panels(4).Tag = Xmain.gsCountry
        .StatusMain.Panels(2).Text = Xmain.gsCurBranch + " " + Xmain.gsBrName
        .Caption = XStd.ModuleName + "(visual T.FAT): " + Trim(Xmain.gsCompanyName) + "-(" + Xmain.gsCurComp + ")" ' now status bar is provided
    End With
End Sub
#End If

Public Function SaveGetPanSize(ByVal mPan As String, ByRef mSize As Integer, ByVal mSaveGet As Boolean) As Integer
    Dim mrs As New ADODB.Recordset
    With mrs
        .CursorLocation = adUseClient
        .Open "Select * from ControlPara Where MemoryVar='" + mPan + "' And Branch='" + Xmain.gsCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        If .EOF Then
            .AddNew
            XStd.ReplFields mrs, Xmain.gsCurBranch
            !MemoryVar = mPan
            !Valu = mSize
            .Update
        End If
        If mSaveGet Then    ' save
            !Valu = mSize
            .Update
        Else
            SaveGetPanSize = !Valu
        End If
        .Close
    End With
    Set mrs = Nothing
End Function

Public Function FindYearCode(ByVal mDate As Date) As String
    Dim rsPeriod As New ADODB.Recordset
    rsPeriod.CursorLocation = adUseClient
    rsPeriod.Open "Select StartDate From tfatPerd Where Code = '" & Xmain.gsCurComp & "' And " & XStd.MMddYY(mDate) & " between StartDate And LastDate", Xmain.gsnTfat, adOpenStatic, adLockReadOnly, adCmdText
    FindYearCode = Xmain.gsCurComp & "00000000"
    If rsPeriod.RecordCount > 0 Then
        FindYearCode = Xmain.gsCurComp & Format(rsPeriod!StartDate, "ddmmyyyy")
    End If
    rsPeriod.Close
    Set rsPeriod = Nothing
End Function

Function GetLastSerialNo(ByVal mCode As String, ByVal mCurBranch As String, ByVal mDate As Date) As Long
    Dim rsSerial As New ADODB.Recordset, mSrltype As Byte
    Dim mPrefix As String, mLen As Integer
    GetLastSerialNo = 1
    If Trim(mCode) = "" Then Exit Function
    rsSerial.CursorLocation = adUseClient
    rsSerial.Open "Select * from ControlPara Where Branch='" + mCurBranch + "';", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    'rsSerial.Open "Select * from ControlPara;", xMain.gsDbDbf, adOpenKeyset, adLockOptimistic
    mSrltype = Xmain.ReadPara(rsSerial, "gpSerialType")
    mPrefix = Xmain.ReadPara(rsSerial, "gpSerialPrefix")
    Select Case mPrefix
    Case 0  ' ymd
        mPrefix = Mid(mDate, 7, 4) + Mid(mDate, 4, 2) + Left(mDate, 2)
    Case 1  ' ym
        mPrefix = Mid(mDate, 7, 4) + Mid(mDate, 4, 2)
    Case 2  ' y
        mPrefix = Mid(mDate, 7, 4)
    Case Else   ' none
        mPrefix = ""
    End Select
    mLen = Len(mPrefix)
    rsSerial.Close
    If mSrltype = 1 Then
        rsSerial.Open "Select BaseGr From ItemMaster Where Code = '" & mCode & "' ", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If rsSerial.RecordCount > 0 Then mCode = rsSerial!BaseGr
        rsSerial.Close
        rsSerial.Open "Select S.SerialNumber From StockSerial S, ItemMaster I Where Substring(S.SerialNumber,1," & mLen & ")='" + mPrefix + "' And ltrim(rtrim(S.SerialNumber)) <> '' and S.Branch = '" & mCurBranch & "' And S.Code = I.Code And I.BaseGr = '" & mCode & "' Order By S.SerialNumber", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    ElseIf mSrltype = 2 Then    'SDS 7-3-2003
        rsSerial.Open "Select SerialNumber From StockSerial Where Substring(SerialNumber,1," & mLen & ")='" + mPrefix + "' And ltrim(rtrim(SerialNumber)) <> '' and Branch = '" & mCurBranch & "' And Code = '" & mCode & "' Order By SerialNumber", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    Else
        rsSerial.Open "Select SerialNumber From StockSerial Where Substring(SerialNumber,1," & mLen & ")='" + mPrefix + "' And ltrim(rtrim(SerialNumber)) <> '' and Branch = '" & mCurBranch & "' Order By SerialNumber", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    End If
    If rsSerial.RecordCount > 0 Then
        rsSerial.MoveLast
        GetLastSerialNo = Val(rsSerial!SerialNumber) + 1
    End If
    rsSerial.Close
    Set rsSerial = Nothing
End Function

Public Function FetchAllocationFields(mrs As ADODB.Recordset, Optional ByVal mFlag As String = "X", Optional ByVal mAlias As String, Optional ByVal mAsFlag As Boolean) As String
    Dim n As Integer, mstr As String
    With mrs
        mstr = ""
        For n = 0 To .Fields.Count - 1
            If UCase(mrs.Fields(n).Name) <> "YEARCODE" Then
                If UCase(Left(.Fields(n).Name, 1)) = mFlag Then
                    If Trim(mAlias) <> "" Then
                        mstr = mstr + mAlias & "." & Trim(.Fields(n).Name) + IIf(mAsFlag = True, " As " + Trim(Mid(.Fields(n).Name, 2)), "") + ","
                    Else
                        mstr = mstr + Trim(.Fields(n).Name) + IIf(mAsFlag = True, " As " + Trim(Mid(.Fields(n).Name, 2)), "") + ","
                    End If
                End If
            End If
        Next
    End With
    If Right(mstr, 1) = "," Then mstr = Left(mstr, Len(mstr) - 1)
    FetchAllocationFields = mstr
End Function

Public Function FindBaseGr(ByVal mCode As String, ByVal mBranch As String, Optional ByVal mType As String = "A") As String
    Dim mGroup As String
    Set Masrs = New ADODB.Recordset
    Masrs.CursorLocation = adUseClient
    FindBaseGr = "AA"
    With Masrs
        If mType = "A" Then
            .Open "Select Code,Grp,BaseGr,AcType from Master Where Code='" + mCode + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        Else
            .Open "Select Code,Grp,BaseGr,AcType from ItemMaster Where Code='" + mCode + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        End If
'        .Find "Code='" + mCode + "'"
        If Not .EOF Then
            FindBaseGr = !BaseGr + !AcType
            Do While True
                If Not .EOF Then mGroup = !Grp Else Exit Do
                .Close
                If mType = "A" Then
                    .Open "Select Code,Grp,BaseGr,AcType from Master Where Code='" + mGroup + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                Else
                    .Open "Select Code,Grp,BaseGr,AcType from ItemMaster Where Code='" + mGroup + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                End If
'                .MoveFirst
'                .Find "Code='" + mGroup + "'"
                If Not .EOF Then
                    If !Code = !Grp Then Exit Do
                    If InStr("LAEI", !BaseGr) = 0 Then
                        FindBaseGr = !BaseGr + !AcType
                    End If
                End If
            Loop
        End If
        .Close
        Set Masrs = Nothing
    End With
End Function

Sub UpAcMas(ByVal mType As String, ByVal mPrefix As String, ByVal mSerial As String, ByVal mCurBranch As String, Optional ByVal mTouch As Currency = 0)
    Dim mGroup As String, mrs As New ADODB.Recordset ', Masrs As New ADODB.Recordset
    Dim mDrAcc As String, mCrAcc As String, n As Byte
    '
    mPrefix = XStd.PadR(mPrefix, 8, " ")
    If mTouch = 0 Then mTouch = XStd.GetDateTimeValue
    If mrs.State = adStateOpen Then mrs.Close
    mrs.CursorLocation = adUseClient
    On Error GoTo UpAcErr
    With mrs
        .Open "Select Code,AltCode,Debit,Credit,RecoFlag,Authorise,TDSFlag,TouchValue from Ledger where YearCode='" + Xmain.gsYearCode + "' And Branch='" + mCurBranch + "' And Type = '" & mType & "' and Prefix = '" & mPrefix & "' and Srl = '" & mSerial & "' Order By Sno", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        .MarshalOptions = adMarshalModifiedOnly
        ' effect of data added into ledger is not always available at this stage, so multiple requery
        n = 1
        Do While .RecordCount = 0
            .Requery
            n = n + 1
            If n > 25 Then Exit Do  ' should not loop for indefinite time
        Loop
        '
        mDrAcc = ""
        mCrAcc = ""
        If .RecordCount > 0 Then .MoveFirst
        Do While Not .EOF
            If Left(!Authorise, 1) = "A" Then
                If !Debit <> 0 And mDrAcc = "" And IIf(Trim(!RecoFlag) <> "", InStr("TB", !RecoFlag) = 0, True) Then mDrAcc = !Code
                If !Credit <> 0 And mCrAcc = "" And IIf(Trim(!RecoFlag) <> "", InStr("TB", !RecoFlag) = 0, True) Then mCrAcc = !Code
            End If
            .MoveNext
        Loop
        ' Updating Alternate Account Code
        On Error Resume Next
        If .RecordCount > 0 Then .MoveFirst
        Do While Not .EOF
            If !Debit <> 0 Then
               If IIf(Trim(!RecoFlag) <> "", InStr("TB", !RecoFlag) = 0, True) Or Trim(!AltCode) = "" Or IsNull(!AltCode) = True Then !AltCode = mCrAcc
            Else
               If IIf(Trim(!RecoFlag) <> "", InStr("TB", !RecoFlag) = 0, True) Or Trim(!AltCode) = "" Or IsNull(!AltCode) = True Then !AltCode = mDrAcc
            End If
            !TouchValue = mTouch
            .Update
            .MoveNext
        Loop
        .Close
    End With
    On Error GoTo 0
    Set mrs = Nothing
    Exit Sub
UpAcErr:
    If Err.Number = -2147467259 Then  ' this record is lock by other user(XYZ)
        Resume
    End If
End Sub

Sub DeUpAcMas(ByVal mType As String, ByVal mPrefix As String, ByVal mSerial As String, ByVal mDelete As String, ByVal mCurBranch As String, Optional ByVal mTouch As Currency = 0, Optional ByVal mCancel As Boolean = False)
    Dim mGroup As String, mrs As New ADODB.Recordset  ', Masrs As New ADODB.Recordset
    mPrefix = XStd.PadR(mPrefix, 8, " ")
    If mrs.State = adStateOpen Then mrs.Close
    mrs.CursorLocation = adUseClient
    '
    If mCancel = False Then
        Xmain.gsDbDbf.Execute "Delete from LedgerBranch where YearCode='" + Xmain.gsYearCode + "' And Branch='" + mCurBranch + "' And Type = '" & mType & "' and Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'"
        Xmain.gsDbDbf.Execute "Delete from Ledger       where YearCode='" + Xmain.gsYearCode + "' And Branch='" + mCurBranch + "' And Type = '" & mType & "' and Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'"
        Xmain.gsDbDbf.Execute "Delete from LedgerNarr   where YearCode='" + Xmain.gsYearCode + "' And Branch='" + mCurBranch + "' And Type = '" & mType & "' and Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'"
    Else
        Xmain.gsDbDbf.Execute "Update LedgerBranch Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',Authorise = 'N'+Right(Authorise,2) , TouchValue = " & mTouch & " where YearCode='" + Xmain.gsYearCode + "' And Branch='" + mCurBranch + "' And Type = '" & mType & "' and Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'"
        Xmain.gsDbDbf.Execute "Update Ledger       Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',Authorise = 'N'+Right(Authorise,2) , TouchValue = " & mTouch & " where YearCode='" + Xmain.gsYearCode + "' And Branch='" + mCurBranch + "' And Type = '" & mType & "' and Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'"
        Xmain.gsDbDbf.Execute "Update LedgerNarr   Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',Authorise = 'N'+Right(Authorise,2) , TouchValue = " & mTouch & " where YearCode='" + Xmain.gsYearCode + "' And Branch='" + mCurBranch + "' And Type = '" & mType & "' and Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'"
    End If
    If mDelete = "D" Or (mDelete = "E" And mType = "IBT") Then
       If mCancel = False Then
            XStd.UpDateDeleteLog Date, Array("Ledger", "LedgerNarr", "LedgerBranch"), "YearCode='" + Xmain.gsYearCode + "' And Type = '" & mType & "' And Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'", mCurBranch, mTouch
       End If
       ' commented by SDS
    End If
End Sub

Public Function FindLastGrp(ByVal mCode As String) As String
    Dim mGroup As String
    Set Masrs = New ADODB.Recordset
    Masrs.CursorLocation = adUseClient
    FindLastGrp = ""
    With Masrs
        .Open "Select Code,Grp from Master Where Code='" + mCode + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If Not .EOF Then
            FindLastGrp = !Grp
            Do While True
                mGroup = !Grp
                .Close
                .Open "Select Code,Grp from Master Where Code='" + mGroup + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                '.MoveFirst
                '.Find "Code='" + mGroup + "'"
                If .EOF = True Then Exit Do
                If !Code = !Grp Then Exit Do
                FindLastGrp = !Code
            Loop
        End If
        If .State = adStateOpen Then .Close
        Set Masrs = Nothing
    End With
End Function

Public Function GetBalance(ByVal mCode As String, ByVal mDate As Date, Optional ByVal mCurBranch As String = "", Optional ByVal mMemo As Boolean = False, Optional ByVal mCurr As Boolean = False) As Currency
    Dim mrs As New ADODB.Recordset
    GetBalance = 0
    If mCurBranch <> "" Then
        If InStr(mCurBranch, "'") = 0 Then mCurBranch = "'" & mCurBranch & "'"
    End If
    '
    If Xmain.gsStProc = True Then
        Dim cmd As New ADODB.Command
        cmd.CommandText = "GetBalance"
        cmd.CommandType = adCmdStoredProc
        XStd.AddParameter cmd, "Code", adVarChar, adParamInput, 9, mCode
        XStd.AddParameter cmd, "Date", adDBTimeStamp, adParamInput, , Replace(XStd.MMddYY(mDate), "'", "")
        XStd.AddParameter cmd, "Branch", adVarChar, adParamInput, 3000, mCurBranch  'Replace(mCurBranch, "'", "")
        XStd.AddParameter cmd, "YearCode", adVarChar, adParamInput, 11, Xmain.gsYearCode
        XStd.AddParameter cmd, "Memo", adVarChar, adParamInput, 60, IIf(mMemo, " ", Xmain.gsMemoString)
        XStd.AddParameter cmd, "Balance", adCurrency, adParamOutput
        cmd.ActiveConnection = Xmain.gsDbDbf
        cmd.Execute
        GetBalance = cmd.Parameters("Balance")
        Set cmd = Nothing
    Else
        With mrs
            .CursorLocation = adUseClient
            If mCurBranch <> "" Then
                .Open "Select Sum(Opening) as mBal from Lastyearbal where YearCode='" + Left(Xmain.gsYearCode, 3) & "00000000" + "' And Branch In(" + mCurBranch + ") And Code='" + mCode + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            Else
                .Open "Select Sum(Opening) as mBal from Lastyearbal where YearCode='" + Left(Xmain.gsYearCode, 3) & "00000000" + "' And Code='" + mCode + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            End If
            If .RecordCount <> 0 Then
                If Not IsNull(!mBal) Then GetBalance = !mBal
            End If
            .Close
            If mCurr = False Then
                If mCurBranch <> "" Then
                    .Open "Select Sum(Debit) as D,Sum(Credit) as C from Ledger where " + IIf(mMemo, " ", Xmain.gsMemoString) + " Code='" + mCode + "' And " & XStd.ConvertDate("DocDate") & " <= " & XStd.MMddYY(mDate) & "  And Branch In(" + mCurBranch + ") And (Left(Ledger.Authorise,1) = 'A' or (Left(Ledger.Authorise,1) = 'N' And Type='PAL'));", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                Else
                    .Open "Select Sum(Debit) as D,Sum(Credit) as C from Ledger where " + IIf(mMemo, " ", Xmain.gsMemoString) + " Code='" + mCode + "' And " & XStd.ConvertDate("DocDate") & " <= " & XStd.MMddYY(mDate) & "  And (Left(Ledger.Authorise,1) = 'A' or (Left(Ledger.Authorise,1) = 'N' And Type='PAL'));", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                End If
                If .RecordCount <> 0 Then
                    If IsNull(!D) = False Then GetBalance = GetBalance + !D
                    If IsNull(!c) = False Then GetBalance = GetBalance - !c
                End If
            Else
                If mCurBranch <> "" Then
                    .Open "Select Sum(Debit/CurrRate) as D,Sum(Credit/CurrRate) as C from Ledger where " + IIf(mMemo, " ", Xmain.gsMemoString) + " Left(YearCode,3)='" + Left(Xmain.gsYearCode, 3) + "' And CurrRate>1 And Code='" + mCode + "' And " & XStd.ConvertDate("DocDate") & " <= " & XStd.MMddYY(mDate) & "  And Branch In(" + mCurBranch + ") And (Left(Ledger.Authorise,1) = 'A' or (Left(Ledger.Authorise,1) = 'N' And Type='PAL'));", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                Else
                    .Open "Select Sum(Debit/CurrRate) as D,Sum(Credit/CurrRate) as C from Ledger where " + IIf(mMemo, " ", Xmain.gsMemoString) + " Left(YearCode,3)='" + Left(Xmain.gsYearCode, 3) + "' And CurrRate>1 And Code='" + mCode + "' And " & XStd.ConvertDate("DocDate") & " <= " & XStd.MMddYY(mDate) & "  And (Left(Ledger.Authorise,1) = 'A' or (Left(Ledger.Authorise,1) = 'N' And Type='PAL'));", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                End If
                If .RecordCount <> 0 Then
                    If IsNull(!D) = False Then GetBalance = GetBalance + !D
                    If IsNull(!c) = False Then GetBalance = GetBalance - !c
                End If
            End If
            .Close
        End With
        Set mrs = Nothing
    End If
End Function

Public Sub DeleteTaxDetail(ByVal myearcode As String, ByVal mCurBranch As String, ByVal mType As String, ByVal mPrefix As String, ByVal mSerial As String, Optional ByVal mCancel As Boolean = False)
    If mCancel = False Then
       Xmain.gsDbDbf.Execute "Delete From TaxDetail Where Branch = '" & mCurBranch & "' And YearCode='" & myearcode & "' And Type = '" & mType & "' And Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'"
    Else
       Xmain.gsDbDbf.Execute "Update TaxDetail Set HWSerial2='" + Right(Xmain.gsHwSerial, 6) + "',Authorise = 'N'+Right(Authorise,2) , TouchValue = " & XStd.GetDateTimeValue & " Where Branch = '" & mCurBranch & "' And YearCode='" & myearcode & "' And Type = '" & mType & "' And Prefix = '" & mPrefix & "' And Srl = '" & mSerial & "'"
    End If
End Sub

Public Function GetAcBalance(ByVal mCode As String, ByVal mDate As Date) As Currency
    Dim mrs As New ADODB.Recordset
    GetAcBalance = 0
        If AccessDatabase = "" Then
            AccessDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
        Else
        End If
        With mrs
            .CursorLocation = adUseClient
            .Open "Select Opening from Master Where ID=" + mCode + "", AccessDatabase, adOpenKeyset, adLockPessimistic
            If .RecordCount <> 0 Then
                If Not IsNull(!Opening) Then GetAcBalance = !Opening
            End If
            .Close
        'AccessDatabase.Close
            .Open "Select isnull(Sum(Debit-Credit),0) as mBal from ContractorLedger Where Code='" + mCode + "' And DocDate <= '" + Format(mDate, "DD-MMM-YYYY") + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .RecordCount <> 0 Then
                If Not IsNull(!mBal) Then GetAcBalance = GetAcBalance + !mBal
            End If
            .Close
         End With
        Set mrs = Nothing
    'End If
End Function




Public Sub UpdateTaxDetail(frTable As ADODB.Recordset, ToTable As ADODB.Recordset, ByVal mSub As String, Optional ByVal mParty As String)
    Dim F As Integer
    On Error Resume Next
    ToTable.AddNew
    XStd.ReplFields ToTable, frTable!Branch, frTable!TouchValue
    For F = 0 To ToTable.Fields.Count - 1
        If Trim(mParty) <> "" And UCase(ToTable.Fields(F).Name) = "SNO" Then
            ToTable.Fields(F) = "00000"
        ElseIf Trim(mParty) <> "" And UCase(ToTable.Fields(F).Name) = "PARTY" Then
            ToTable.Fields(F) = mParty
        ElseIf Trim(mParty) <> "" And UCase(ToTable.Fields(F).Name) = "CODE" Then
            ToTable.Fields(F) = ""
        ElseIf Trim(mParty) <> "" And UCase(ToTable.Fields(F).Name) = "NOTINSTOCK" Then
            If InStr("IP ", mSub) > 0 Then
                ToTable.Fields(F) = True
            Else
                ToTable.Fields(F) = False
            End If
        Else
            ToTable.Fields(F) = frTable.Fields(ToTable.Fields(F).Name).Value
        End If
    Next
    ToTable!TouchValue = frTable!TouchValue
    ToTable.Update
End Sub

Public Function CollectCostValues(ByVal msql As String) As String
    Dim rsCostLedger As New ADODB.Recordset
    '
    rsCostLedger.CursorLocation = adUseClient
    rsCostLedger.Open "Select CostGrp,CostCode,Debit,Credit From CostLedger Where " + msql, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    CollectCostValues = ""
    With rsCostLedger
        If .RecordCount > 0 Then
            Do While Not .EOF
                CollectCostValues = CollectCostValues & (XStd.PadR(Trim(!CostGrp), 6, " ") & "+" & XStd.PadR(Trim(!CostCode), 6, " ") & "=" & Format(Abs(!Debit - !Credit), "0.00#") & "~")
                .MoveNext
            Loop
        End If
        .Close
    End With
    Set rsCostLedger = Nothing
End Function

Public Function UpDateCostValues(GridCostCenter As MSHFlexGrid, ByVal mMain As String, ByVal mSub As String, ByVal mType As String, ByVal mPrefix As String, ByVal mDocdate As Date, ByVal mSerial As String, ByVal mCurBranch As String, Optional ByVal lReverse As Boolean = False, Optional ByVal mAuthorise As String, Optional ByVal mTouch As Currency = 0) As Boolean
    Dim x As Long, cCoststr As String, cCode As String
    Dim n As Long, c As Integer, K As Integer, R As Long
    Dim mGrp As String, mCCd As String
    Dim namt As Currency, msql As String
    If mTouch = 0 Then mTouch = XStd.GetDateTimeValue
    mPrefix = XStd.PadR(mPrefix, 8, " ")
    UpDateCostValues = True
    With GridCostCenter
        For x = 1 To .Rows - 1
            cCoststr = Trim(.TextMatrix(x, 5))
            If Trim(cCoststr) <> "" Then
                c = XStd.StrHowMany(cCoststr, "~")
                n = 1
                namt = 0
                mGrp = ""
                mCCd = ""
                For K = 1 To c
                    cCode = Mid(cCoststr, n, InStr(n + 1, cCoststr, "~") - n)
                    n = n + Len(Trim(cCode)) + 1
                    mGrp = Trim(Left(cCode, 6))
                    mCCd = Trim(Mid(cCode, 8, 6))
                    namt = Val(Mid(cCode, 15))
                    msql = ""
                    If Val(namt) > 0 Then
                       msql = "Insert Into CostLedger(xBranch,Branch, MainType, SubType, Type, Prefix, DocDate, Srl, Sno, Code, CostGrp, CostCode, TouchValue, Authorise,YearCode,Debit,Credit) Values("
                       msql = msql & "'" & IIf(Trim(.TextMatrix(x, 7)) <> "", .TextMatrix(x, 7), mCurBranch) & "',"
                       msql = msql & "'" & mCurBranch & "',"
                       msql = msql & "'" & mMain & "',"
                       msql = msql & "'" & mSub & "',"
                       msql = msql & "'" & mType & "',"
                       msql = msql & "'" & mPrefix & "',"
                       msql = msql & XStd.MMddYY(mDocdate) & ","
'                       mSql = mSql & XStd.MmDdYy(XStd.ctod(.TextMatrix(x, 6))) & ","
                       msql = msql & "'" & mSerial & "',"
                       msql = msql & "'" & .TextMatrix(x, 0) & "',"
                       msql = msql & "'" & .TextMatrix(x, 4) & "',"
                       msql = msql & "'" & mGrp & "',"
                       msql = msql & "'" & mCCd & "',"
                       msql = msql & mTouch & ","
                       msql = msql & "'" & mAuthorise & "','" + Xmain.gsYearCode + "',"
                       If lReverse = False Then
                            If Val(GridCostCenter.TextMatrix(x, 2)) > 0 Then
                               msql = msql & namt & ","
                               msql = msql & 0 & ")"
                            Else
                               msql = msql & 0 & ","
                               msql = msql & namt & ")"
                            End If
                       Else
                            If Val(GridCostCenter.TextMatrix(x, 2)) > 0 Then
                               msql = msql & 0 & ","
                               msql = msql & namt & ")"
                            Else
                               msql = msql & namt & ","
                               msql = msql & 0 & ")"
                            End If
                       End If
                       Xmain.gsDbDbf.Execute msql
                    End If
                Next
            End If
        Next
   End With
End Function

Public Function CalBalance(ByVal mCode As String, ByVal mCurBranch As String, Optional ByVal bOpening As Boolean = False) As Currency
    Dim mrs As New ADODB.Recordset
    CalBalance = 0
    With mrs
        .CursorLocation = adUseClient
        If bOpening = False Then
            .Open "Select (Opening+TotalDebit-TotalCredit) as mBal from Lastyearbal where YearCode='" + Left(Xmain.gsYearCode, 3) & "00000000" + "' And Branch='" + mCurBranch + "' And Code='" + mCode + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        Else
            .Open "Select Opening as mBal from lastyearbal where YearCode='" + Left(Xmain.gsYearCode, 3) & "00000000" + "' And Branch='" + mCurBranch + "' And Code='" + mCode + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        End If
        If .RecordCount <> 0 Then
            If Not IsNull(!mBal) Then CalBalance = !mBal
        End If
        .Close
    End With
    Set mrs = Nothing
End Function

Public Function PartiesInArea(ByVal sArea As String) As String
    If Trim(sArea) = "" Then Exit Function
    Dim rsAddress As New ADODB.Recordset
    Dim sStr As String, sCodes As String
    sStr = "SELECT Distinct Code FROM Address "
    sStr = sStr & "WHERE Area IN (" & sArea & ")"
    With rsAddress
        .CursorLocation = adUseClient
        .Open sStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        Do While Not .EOF
             sCodes = sCodes & "'" & !Code & "',"
            .MoveNext
        Loop
        .Close
    End With
    Set rsAddress = Nothing
    If Right(sCodes, 1) = "," Then sCodes = Left(sCodes, Len(sCodes) - 1)
    PartiesInArea = sCodes
End Function

Public Function CollectAcHead(ByVal mCode As String, Optional ByVal mSeperator As String = ",", Optional ByVal NotInString As String) As String
    Dim rsMas As New ADODB.Recordset
    rsMas.CursorLocation = adUseClient
    rsMas.Open "Select * From Master Where HeadCode = '" & mCode & "'", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If rsMas.RecordCount > 0 Then
       rsMas.MoveFirst
       Do While Not rsMas.EOF
          If Trim(NotInString) = "" Then
              CollectAcHead = CollectAcHead + rsMas!Code & mSeperator
          Else
             If InStr(NotInString, rsMas!Code & mSeperator) = 0 Then
                CollectAcHead = CollectAcHead + rsMas!Code & mSeperator
             End If
          End If
          rsMas.MoveNext
       Loop
    End If
    rsMas.Close
    Set rsMas = Nothing
End Function

#If NatureLiteMas <> 1 And NatureLiteData <> 1 Then
Public Sub RepairOS(ByVal mCode As String, ByVal mCurBranch As String, Optional ByVal mSetOS As Boolean = False)
    Dim mrs As New ADODB.Recordset, LedRs As New ADODB.Recordset
    Dim mOp As Currency, mOsRs As New ADODB.Recordset
    Dim m As Currency, mMain As String, mSub As String, mFind As Boolean, mType As String
    Dim mStartDate As Date
    '
    XStd.IamReady "Checking Outstanding, Please Wait..."
    On Error GoTo mError
    Xmain.gsDbDbf.BeginTrans
    '   1.  Check the opening breakup with opening balance in master..they have to be tallying.
    '   2.  Replace all pending balances with Amt.
    '   3.  Compare documents from Ledger with Outstanding,
    '        If not found in outstanding statement, then add those documents.
    '        Compare Documents from Outstanding with Ledger.
    '        If not found in Ledger, then delete them from Outstanding.
    '   4.  Scan all the documents with flag=" ", and find corresponding document with flag<>" "
    '        if not found then delete the document with " "
    '   5.  Scan all the documents with flag=" ", and post the pending amount into the Amt.
    '   6.  If the sum of adjustment for the documents with flag=" ", goes more than Amt then remove the adjustments.
    '
    With mrs
        '   2.  Replace all pending balances with Amt.
        If mSetOS Then
            Dim rsOsA As New ADODB.Recordset
            Dim rsOsR As New ADODB.Recordset
            Dim mFlag1 As String, mFlag2 As String
            rsOsA.CursorLocation = adUseClient
            rsOsR.CursorLocation = adUseClient
            rsOsA.Open "Select * From Outstanding Where Code='" + mCode + "' And Branch='" + mCurBranch + "' And ltrim(rtrim(Flag))<>''", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
            If rsOsA.RecordCount > 0 Then
                Do While Not rsOsA.EOF
                    mFlag1 = rsOsA!Flag
                    If rsOsR.State = adStateOpen Then rsOsR.Close
                    rsOsR.Open "Select * From Outstanding Where Code='" + mCode + "' And Branch='" + mCurBranch + "' And ltrim(rtrim(Flag))='' And aYearCode+aType+aPrefix+aSno+aSerial = '" + rsOsA!YearCode + rsOsA!Type + rsOsA!Prefix + rsOsA!Sno + rsOsA!Srl + "'", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
                    If rsOsR.RecordCount > 0 Then
                        Do While Not rsOsR.EOF
                            mFlag2 = XStd.MultipleFind("N", rsOsA, "Select Flag From Outstanding Where Code='" + mCode + "' And Branch='" + mCurBranch + "' And ltrim(rtrim(Flag))<>'' And YearCode+Type+Prefix+Sno+Srl = '" + rsOsR!YearCode + rsOsR!Type + rsOsR!Prefix + rsOsR!Sno + rsOsR!Srl + "'", "Flag")
                            If mFlag1 = mFlag2 Then
                                Xmain.gsDbDbf.Execute "Delete From Outstanding Where Code='" + mCode + "' And Branch='" + mCurBranch + "' And ltrim(rtrim(Flag))='' And YearCode+Type+Prefix+Sno+Srl = '" + rsOsA!YearCode + rsOsA!Type + rsOsA!Prefix + rsOsA!Sno + rsOsA!Srl + "'"
                                Xmain.gsDbDbf.Execute "Delete From Outstanding Where Code='" + mCode + "' And Branch='" + mCurBranch + "' And ltrim(rtrim(Flag))='' And YearCode+Type+Prefix+Sno+Srl = '" + rsOsR!YearCode + rsOsR!Type + rsOsR!Prefix + rsOsR!Sno + rsOsR!Srl + "'"
                            End If
                            rsOsR.MoveNext
                        Loop
                    End If
                    rsOsA.MoveNext
                Loop
            End If
            If rsOsA.State = adStateOpen Then rsOsA.Close
            If rsOsR.State = adStateOpen Then rsOsR.Close
            Set rsOsA = Nothing
            Set rsOsR = Nothing
            '
            Xmain.gsDbDbf.Execute "Update Outstanding Set Amount=Round(Amount," & Xmain.gsCurrDec & "),Pending=Round(Pending," & Xmain.gsCurrDec & ") where Code='" + mCode + "' And Branch='" + mCurBranch + "'"
            If Xmain.gsAccess Then
                Xmain.gsDbDbf.Execute "Update Outstanding Set Pending=Amount where Code='" + mCode + "' And Branch='" + mCurBranch + "' And trim(Flag)<>''"
            Else
                Xmain.gsDbDbf.Execute "Update Outstanding Set Pending=Amount where Code='" + mCode + "' And Branch='" + mCurBranch + "' And ltrim(rtrim(Flag))<>''"
            End If
        End If
        '
        .CursorLocation = adUseClient
        .Open "Select StartDate from TfatPerd Where Code='" + Xmain.gsCurComp + "' Order by StartDate", Xmain.gsnTfat, adOpenStatic, adLockReadOnly, adCmdText
        mStartDate = mrs!StartDate
        .Close
        '
        ' 1. check opening breakup
        LedRs.CursorLocation = adUseClient
        LedRs.Open "Select * from Ledger where " + Xmain.gsMemoString + " Branch='" + mCurBranch + "' And Code='" + mCode + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        
''''        ' Comment by tapan 23-12-2003
''''        Set Masrs = New ADODB.Recordset
''''        XStd.IamReady "Checking Opening.."
''''        Masrs.CursorLocation = adUseClient
''''        Masrs.Open "Select * from LastYearBal where YearCode='" + Left(xMain.gsYearCode, 3) & "00000000" + "' And Code='" + mCode + "' And Branch='" + mCurBranch + "'", xMain.gsDbDbf, adOpenKeyset, adLockOptimistic
''''        If Not Masrs.BOF Then Masrs.MoveFirst
''''        Masrs.Find "Code='" + mCode + "'"
''''        If Not Masrs.EOF Then mOp = IIf(IsNull(Masrs!Opening), 0, Masrs!Opening)
''''        m = 0
''''        If .State = adStateOpen Then .Close
''''        .CursorLocation = adUseClient
''''        If xMain.gsAccess = True Then
''''            .Open "Select Sum(IIF(Flag='D',Amount,0)) as mDr,Sum(IIF(Flag='C',Amount,0)) as mCr from Outstanding where Code='" + mCode + "' And Branch='" + mCurBranch + "' And Flag<>' ' And DocDate<" & XStd.MmDdYy(mStartDate), xMain.gsDbDbf, adOpenKeyset, adLockOptimistic
''''        Else
''''            .Open "Select Sum(case when Flag='D' then Amount else 0 end) as mDr,Sum(case when Flag='C' then Amount else 0 end) as mCr from Outstanding where Code='" + mCode + "' And Branch='" + mCurBranch + "' And Flag<>'' And DocDate<" & XStd.MmDdYy(mStartDate), xMain.gsDbDbf, adOpenKeyset, adLockOptimistic
''''        End If
''''        If .RecordCount > 0 Then
''''            If Not IsNull(!mDr) And Not IsNull(!mCr) Then m = !mDr - !mCr
''''        End If
''''        .Close
''''        If m <> mOp Then   ' delete documents if opening doesn't match, it also removes documents with flag=" " and flag<>" "
''''            ''xMain.gsDbDbf.Execute "DELETE from Outstanding where Code='" + mCode + "' And Branch='" + mCurBranch + "' And DocDate<" & XStd.MmDdYy(mStartDate)
''''            If (mOp - m) <> 0 Then
''''                ' add opening breakup entry-equal to opening in master
''''                .Open "Select * from Outstanding where 1=2", xMain.gsDbDbf, adOpenKeyset, adLockOptimistic
''''                mType = FindBaseGr(mCode, mCurBranch)
''''                If InStr("DU", Left(mType, 1)) Then
''''                    mMain = IIf(mOp - m > 0, "SL", "RC")
''''                    mSub = IIf(mOp - m > 0, "RS", "BR")
''''                    mType = IIf(mOp - m > 0, "SAL", "BRC")
''''                Else
''''                    mMain = IIf(mOp - m < 0, "PR", "PM")
''''                    mSub = IIf(mOp - m < 0, "RP", "BP")
''''                    mType = IIf(mOp - m < 0, "PUR", "BPM")
''''                End If
''''                .AddNew
''''                XStd.ReplFields mRs, mCurBranch
''''                !Maintype = mMain
''''                !Subtype = mSub
''''                !Type = mType
''''                !Srl = "Op" + mCode
''''                !DocDate = mStartDate - 1
''''                !Sno = XStd.PadR(Right(str(Year(!DocDate)), 2) + Trim(str(Month(!DocDate))), 5, "0")
''''                !Prefix = Format(!DocDate, "yyyymmdd")  ' GetPrefix(mType, xMain.gdtStartDate - 1, mCurBranch)
''''                !Amount = Abs((mOp - m))
''''                !Pending = Abs(mOp - m)
''''                !flag = IIf(mOp - m > 0, "D", "C")
''''                !aPrefix = !Prefix
''''                !AMainType = mMain
''''                !ASubType = mSub
''''                !aType = mType
''''                !aSerial = !Srl
''''                !aSno = !Sno
''''                !code = mCode
''''                !Yearcode = xMain.gsCurComp + Format(mStartDate, "ddmmyyyy")
''''                !aYearCode = !Yearcode
''''                .Update
''''                .Close
''''            End If
''''        End If
        
        '
        '   3.  Compare documents from Ledger with Outstanding,
        '        If not found in outstanding statement, then add those documents.
        If .State = adStateOpen Then .Close
        .CursorLocation = adUseClient
        If Not LedRs.BOF Then LedRs.MoveFirst
            Do While Not LedRs.EOF
                XStd.IamReady "Checking Ledger with O/S..#" & LedRs.Bookmark & "/" & LedRs.RecordCount & " " & LedRs!Type + LedRs!Srl & " " & LedRs!Docdate
                If .State = adStateOpen Then .Close
                .CursorLocation = adUseClient
                If Xmain.gsAccess = True Then
                    .Open "Select * from Outstanding where trim(Flag)<>'' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And YearCode='" + LedRs!YearCode + "' And Type='" + LedRs!Type + "' And Prefix='" + LedRs!Prefix + "' And Srl='" + LedRs!Srl + "' And Sno='" + LedRs!Sno + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                Else
                    .Open "Select * from Outstanding where ltrim(rtrim(Flag))<>'' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And YearCode='" + LedRs!YearCode + "' And Type='" + LedRs!Type + "' And Prefix='" + LedRs!Prefix + "' And Srl='" + LedRs!Srl + "' And Sno='" + LedRs!Sno + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                End If
                If .EOF = True Then
                    .AddNew
                    XStd.ReplFields mrs, mCurBranch
                    !Maintype = LedRs!Maintype
                    !SubType = LedRs!SubType
                    !Type = LedRs!Type
                    !Amount = LedRs!Debit + LedRs!Credit
                    !Pending = LedRs!Debit + LedRs!Credit
                    !Prefix = LedRs!Prefix
                    !YearCode = LedRs!YearCode
                    !Srl = LedRs!Srl
                    !Sno = LedRs!Sno
                    !Docdate = LedRs!Docdate
                    !ValueDate = !Docdate
                    !Flag = IIf(LedRs!Debit > 0, "D", "C")
                    !aPrefix = LedRs!Prefix
                    !aMaintype = LedRs!Maintype
                    !aSubType = LedRs!SubType
                    !aType = LedRs!Type
                    !aSerial = LedRs!Srl
                    !Asno = LedRs!Sno
                    !Code = mCode
                    !aYearCode = LedRs!YearCode
                    !TouchValue = Xmain.gsLoginValue
                    .Update
                Else
                    If !Amount <> (LedRs!Debit + LedRs!Credit) Then
                       ''If !Amount < (LedRs!Debit + LedRs!Credit) Then
                       ''   !Pending = !Pending + ((LedRs!Debit + LedRs!Credit) - !Amount)
                       ''Else
                       ''   !Pending = !Pending - (!Amount - (LedRs!Debit + LedRs!Credit))
                       ''End If
                       !Amount = (LedRs!Debit + LedRs!Credit)
                       !Pending = (LedRs!Debit + LedRs!Credit)
                       .Update
                    End If
                    If LedRs!Debit <> 0 And mrs!Flag <> "D" Then
                        mrs!Flag = "D"
                        mrs!TouchValue = Xmain.gsLoginValue
                        mrs.Update
                    End If
                    If LedRs!Credit <> 0 And mrs!Flag <> "C" Then
                        mrs!Flag = "C"
                        mrs!TouchValue = Xmain.gsLoginValue
                        mrs.Update
                    End If
                End If
                LedRs.MoveNext
                .Close
            Loop    ' While LedRs!Code = mCode
        '        Compare Documents from Outstanding with Ledger.
        '        If not found in Ledger, then delete them from Outstanding.
        If .State = adStateOpen Then .Close
        .CursorLocation = adUseClient
        If Xmain.gsAccess Then
            .Open "Select * from Outstanding where trim(Flag)<>'' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And DocDate>" & XStd.MMddYY(mStartDate), Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        Else
            .Open "Select * from Outstanding where ltrim(rtrim(Flag))<>'' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And DocDate>" & XStd.MMddYY(mStartDate), Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        End If
mAgain:
        Do While Not .EOF
            XStd.IamReady "Checking O/S with Ledger..#" & .Bookmark & "/" & .RecordCount & " " + !Type + !Srl & " " & !Docdate
            mFind = XStd.MultiFind(LedRs, Array("Branch='" + !Branch + "'", "YearCode='" + !YearCode + "'", "Type='" + !Type + "'", "Prefix='" + !Prefix + "'", "Srl='" + !Srl + "'", "Sno='" + !Sno + "'"))
            If Not mFind Then
                mType = !YearCode + !Type + !Prefix + !Sno + !Srl + !aYearCode + !aType + !aPrefix + !Asno + !aSerial
                Xmain.gsDbDbf.Execute "Delete from Outstanding where Branch='" + mCurBranch + "' And YearCode + Type + Prefix + Sno + Srl + aYearCode + aType + aPrefix + aSno + aSerial='" + mType + "'"
                .Requery
                .MoveFirst
                GoTo mAgain
            Else
                mFind = XStd.MultiFind(LedRs, Array("Branch='" + !Branch + "'", "YearCode='" + !aYearCode + "'", "Type='" + !aType + "'", "Prefix='" + !aPrefix + "'", "Srl='" + !aSerial + "'", "Sno='" + !Asno + "'"))
                If Not mFind Then
                    mType = !YearCode + !Type + !Prefix + !Sno + !Srl + !aYearCode + !aType + !aPrefix + !Asno + !aSerial
                    Xmain.gsDbDbf.Execute "Delete from Outstanding where Branch='" + mCurBranch + "' And YearCode + Type + Prefix + Sno + Srl + aYearCode + aType + aPrefix + aSno + aSerial='" + mType + "'"
                    .Requery
                    .MoveFirst
                    GoTo mAgain
                End If
            End If
            .MoveNext
            If .EOF Then Exit Do
        Loop
        .Close  '  Close o/s recordset
        ' delete duplicate records from outstanding
        '
        If .State = adStateOpen Then .Close
        .CursorLocation = adUseClient
        .Open "Select * from Outstanding where Code='" + mCode + "' And Branch='" + mCurBranch + "' Order by YearCode+Type+Prefix+Sno+Srl+aYearCode+aType+aPrefix+aSno+aSerial", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        Do While .EOF = False
            XStd.IamReady "Checking Duplicate records in O/S..#" & .Bookmark & "/" & .RecordCount & " " + !Type + !Srl & " " & !Docdate
            mType = !YearCode + !Type + !Prefix + !Sno + !Srl + !aYearCode + !aType + !aPrefix + !Asno + !aSerial
            .MoveNext
            If .EOF = True Then Exit Do
            Do While !YearCode + !Type + !Prefix + !Sno + !Srl + !aYearCode + !aType + !aPrefix + !Asno + !aSerial = mType And .EOF = False
                .Delete
                .UpdateBatch
                .MoveNext
                If .EOF = True Then Exit Do
            Loop
        Loop
        '   4.  Scan all the documents with flag=" ", and find corresponding document with flag<>" "
        '        if not found then delete the document with " ". As the document with " ", must always have the document with flag<>" "
        If .State = adStateOpen Then .Close
        .CursorLocation = adUseClient
        If Xmain.gsAccess Then
            .Open "Select * from Outstanding where trim(Flag)='' And Code='" + mCode + "' And Branch='" + mCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        Else
            .Open "Select * from Outstanding where ltrim(rtrim(Flag))='' And Code='" + mCode + "' And Branch='" + mCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        End If
        Do While Not .EOF
            XStd.IamReady "Checking O/S for Adjustments..#" & .Bookmark & "/" & .RecordCount & " " + !Type + !Srl & " " & !Docdate
            If mOsRs.State = adStateOpen Then mOsRs.Close
            mOsRs.CursorLocation = adUseClient
            mOsRs.Open "Select * from Outstanding where ltrim(rtrim(Flag))<>'' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And Type='" + !Type + "' And Prefix='" + !Prefix + "' And Srl='" + !Srl + "' And Sno='" + !Sno + "' And YearCode='" + !YearCode + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
            If mOsRs.EOF = True Then
                Xmain.gsDbDbf.Execute "Delete from Outstanding Where ltrim(rtrim(Flag))='' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And Type='" + !Type + "' And Prefix='" + !Prefix + "' And Srl='" + !Srl + "' And Sno='" + !Sno + "' And YearCode='" + !YearCode + "'"
'                .Requery
'                .MoveFirst
                .MoveNext
            Else
                .MoveNext
            End If
            mOsRs.Close
            If .EOF Then Exit Do
        Loop
        If .State = adStateOpen Then .Close
        If mOsRs.State = adStateOpen Then mOsRs.Close
        .CursorLocation = adUseClient
        If Xmain.gsAccess Then
            .Open "Select * from Outstanding where trim(Flag)='' And Code='" + mCode + "' And Branch='" + mCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        Else
            .Open "Select * from Outstanding where ltrim(rtrim(Flag))='' And Code='" + mCode + "' And Branch='" + mCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        End If
        Do While Not .EOF
            XStd.IamReady "Checking O/S for Adjustments..#" & .Bookmark & "/" & .RecordCount & " " + !Type + !Srl & " " & !Docdate
            If mOsRs.State = adStateOpen Then mOsRs.Close
            mOsRs.CursorLocation = adUseClient
            mOsRs.Open "Select * from Outstanding where ltrim(rtrim(Flag))='' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And YearCode = '" & !aYearCode & "' And Type='" + !aType + "' And Prefix='" + !aPrefix + "' And Srl='" + !aSerial + "' And Sno='" + !Asno + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If mOsRs.EOF Then
                .Delete
                .Update
            End If
            mOsRs.Close
            .MoveNext
            If .EOF Then Exit Do
        Loop
        '   5.  Scan all the documents with flag=" ", and post the pending amount into the documents with flag<>" ".
        If mOsRs.State = adStateOpen Then mOsRs.Close
        mOsRs.CursorLocation = adUseClient
        If Xmain.gsAccess Then
            mOsRs.Open "Select * from Outstanding where trim(Flag)<>'' And Code='" + mCode + "' And Branch='" + mCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        Else
            mOsRs.Open "Select * from Outstanding where ltrim(rtrim(Flag))<>'' And Code='" + mCode + "' And Branch='" + mCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        End If
        If mOsRs.RecordCount > 0 Then mOsRs.MoveFirst
        Do While Not mOsRs.EOF
            XStd.IamReady "Updating O/S Adjustments (Pending)..#" & mOsRs.Bookmark & "/" & mOsRs.RecordCount & " " + mOsRs!Type + mOsRs!Srl & " " & mOsRs!Docdate
            .Filter = ""
            .Filter = "Branch='" + mOsRs!Branch + "' And YearCode = '" & mOsRs!YearCode & "' And Type='" + mOsRs!Type + "' And Prefix='" + mOsRs!Prefix + "' And Srl='" + mOsRs!Srl + "' And Sno='" + mOsRs!Sno + "'"
            mOp = 0
            Do While Not .EOF
                mOp = mOp + !Amount
                .MoveNext
            Loop
            mOp = XStd.Round(mOp, Xmain.gsCurrDec)
            '   6.  If the sum of adjustment for the documents with flag=" ", goes more than Amt then remove the adjustments.
            If mOp > mOsRs!Amount Then
                Xmain.gsDbDbf.Execute "Delete from Outstanding where ltrim(rtrim(Flag))='' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And Branch='" + mOsRs!Branch + "' And YearCode = '" & mOsRs!YearCode & "' And Type='" + mOsRs!Type + "' And Prefix='" + mOsRs!Prefix + "' And Srl='" + mOsRs!Srl + "' And Sno='" + mOsRs!Sno + "'"
                .Requery
            Else
                mOsRs!Pending = XStd.Round(mOsRs!Amount - mOp, Xmain.gsCurrDec)
            End If
            .Filter = ""
            mOsRs.MoveNext
        Loop
        '
        If mOsRs.RecordCount > 0 Then mOsRs.MoveFirst
        Do While Not mOsRs.EOF
            XStd.IamReady "Updating O/S Adjustments (Pending)..#" & mOsRs.Bookmark & "/" & mOsRs.RecordCount & " " + mOsRs!Type + mOsRs!Srl & " " & mOsRs!Docdate
            .Filter = ""
            .Filter = "Branch='" + mOsRs!Branch + "' And aYearCode = '" & mOsRs!YearCode & "' And aType='" + mOsRs!Type + "' And aPrefix='" + mOsRs!Prefix + "' And aSerial='" + mOsRs!Srl + "' And aSno='" + mOsRs!Sno + "'"
            mOp = 0
            Do While Not .EOF
                mOp = mOp + !Amount
                .MoveNext
            Loop
            mOp = XStd.Round(mOp, Xmain.gsCurrDec)
            '   6.  If the sum of adjustment for the documents with flag=" ", goes more than Amt then remove the adjustments.
            If mOp > mOsRs!Amount Then
                Xmain.gsDbDbf.Execute "Delete from Outstanding where ltrim(rtrim(Flag))='' And Code='" + mCode + "' And Branch='" + mCurBranch + "' And Branch='" + mOsRs!Branch + "' And YearCode = '" & mOsRs!YearCode & "' And Type='" + mOsRs!Type + "' And Prefix='" + mOsRs!Prefix + "' And Srl='" + mOsRs!Srl + "' And Sno='" + mOsRs!Sno + "'"
                .Requery
            Else
                mOsRs!Pending = XStd.Round(mOsRs!Amount - mOp, Xmain.gsCurrDec)
            End If
            .Filter = ""
            mOsRs.MoveNext
        Loop
        '
        mOsRs.Close
        .Close
        LedRs.Close
    End With
    Set Masrs = Nothing
    Set mrs = Nothing
    Set LedRs = Nothing
    Set mOsRs = Nothing
    Xmain.gsDbDbf.CommitTrans
    Exit Sub
mError:
    Set Masrs = Nothing
    Set mrs = Nothing
    Set LedRs = Nothing
    Set mOsRs = Nothing
    Xmain.gsDbDbf.RollbackTrans
End Sub
#End If

Function FlexGridPrint(mmGrid As Object, Optional ByVal mString As Variant = "", Optional ByVal mAccount As String = "", Optional ByVal mmOffset As Integer = 0, Optional ByVal mNewPage As Boolean = True, Optional ByVal ShowGridPrint As Boolean = True, Optional ByVal mVariable, Optional ByVal mPrev As String = "G", Optional mFile As String = "") As Long
    Dim mRss As New ADODB.Recordset, mTag As String
    'MsgBox "2"
    Load frmGridPrint
    mRss.CursorLocation = adUseClient
    mRss.Open "Select * from TfatSearch Where Code='" + mmGrid.Tag + "' Order By Sno;", Xmain.gsnTfat, adOpenStatic, adLockReadOnly, adCmdText
    '
    If Not mRss.BOF Then
        frmGridPrint.optOrient(0).Value = Not mRss!PageOrient
        frmGridPrint.optOrient(1).Value = Not frmGridPrint.optOrient(0).Value
    End If
    frmGridPrint.Show vbModal
    mTag = frmGridPrint.Tag
    Unload frmGridPrint
    Set frmGridPrint = Nothing
    '
    If mTag = "S" Then
        xPrint.FlexGridPrint mmGrid, mString, mAccount, mmOffset, mNewPage, mVariable, mPrev, mFile
        FlexGridPrint = True
    Else
        FlexGridPrint = False
    End If
End Function

Public Function AutoGenExcInvNo(ByVal mBranch As String) As Long
    Dim ItExcRs As New ADODB.Recordset
    AutoGenExcInvNo = 1
    On Error Resume Next
    ItExcRs.CursorLocation = adUseClient
    '
    If Xmain.gsAccess = True Then
        'ItExcRs.Open "Select Max(Val(ExcInvNo)) as InvNo from StockExcise Where IsNotExcise = 0 And Branch = '" & xMain.gsCurBranch & "' And Type = '" & mType & "'", xMain.gsDbDbf, adOpenDynamic, adLockReadOnly
        ItExcRs.Open "Select Max(Val(ExcInvNo)) as InvNo from StockExcise Where ((MainType='SL' And SubType<>'NS' And SubType<>'SX') or SubType='NP' or subtype='PX') And IsNotExcise = 0 And Branch = '" & mBranch & "' ", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    Else
        'ItExcRs.Open "Select Max(convert(Int,ExcInvNo)) as InvNo from StockExcise Where IsNotExcise = 0 And Branch = '" & xMain.gsCurBranch & "' And Type = '" & mType & "'", xMain.gsDbDbf, adOpenDynamic, adLockReadOnly
        ItExcRs.Open "Select Max(Convert(Int,ExcInvNo)) as InvNo from StockExcise Where ((MainType='SL' And SubType<>'NS' And SubType<>'SX') or SubType='NP' or subtype='PX' or subType='IS') And IsNotExcise = 0 And Branch = '" & mBranch & "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    End If
    '
    If ItExcRs.RecordCount > 0 Then
        If IsNull(ItExcRs!InvNo) = False Then AutoGenExcInvNo = Val(ItExcRs!InvNo) + 1
    End If
    If ItExcRs.State = adStateOpen Then ItExcRs.Close
End Function

Public Sub UpdateDocPrint(ByVal mtable As String, ByVal mBranch As String, ByVal myearcode As String, ByVal mType As String, ByVal mPrefix As String, ByVal mSerial As String)
    Xmain.gsDbDbf.Execute "Update DocPrint Set NoOfPrints=0 WHERE Branch='" & mBranch & "' And YearCode='" & myearcode & "' And Type='" + mType + "' And Prefix='" + XStd.PadR(mPrefix, 8, " ") + "' And Srl='" + mSerial + "'"
    Xmain.gsDbDbf.Execute "Update " + mtable + " Set NoOfPrints=0 WHERE Branch='" & mBranch & "' And YearCode='" & myearcode & "' And Type='" + mType + "' And Prefix='" + XStd.PadR(mPrefix, 8, " ") + "' And Srl='" + mSerial + "'"
End Sub

Public Sub GridClone(GridFace1 As Object, GridFace2 As Object)
    Dim m As Integer, n As Integer
    With GridFace2
        .Tag = GridFace1.Tag
        .Gridlines = GridFace1.Gridlines
        .MergeCells = GridFace1.MergeCells
        .FixedRows = 0
        .FixedCols = 0
        .Width = GridFace1.Width
        .WordWrap = GridFace1.WordWrap
        On Error Resume Next
        Set .FontFixed = GridFace1.FontFixed
        Set .Font = GridFace1.Font
        On Error GoTo 0
        .Rows = GridFace1.FixedRows
        .Cols = GridFace1.Cols
        .BackColorFixed = .BackColor
        For m = 0 To GridFace1.FixedRows - 1
            GridFace1.Row = m
            .Row = GridFace1.Row
            .RowHeight(m) = GridFace1.RowHeight(m)
            .MergeRow(m) = GridFace1.MergeRow(m)
            For n = 0 To .Cols - 1
                 GridFace1.Col = n
                .Col = GridFace1.Col
                .ColWidth(Val(n)) = GridFace1.ColWidth(Val(n))
                .MergeCol(n) = GridFace1.MergeCol(n)
                .TextMatrix(m, n) = GridFace1.TextMatrix(m, n)
                .CellAlignment = GridFace1.ColAlignment(n)  'GridFace1.CellAlignment
                .CellFontName = GridFace1.CellFontName
                .CellFontSize = GridFace1.CellFontSize
                .CellFontBold = GridFace1.CellFontBold
                .CellFontWidth = GridFace1.CellFontWidth
                .CellFontItalic = GridFace1.CellFontItalic
                .CellFontUnderline = GridFace1.CellFontUnderline
                .CellFontStrikeThrough = GridFace1.CellFontStrikeThrough
                .CellForeColor = GridFace1.CellForeColor
                .CellAlignment = flexAlignCenterCenter
                '.CellFontBold = GridFace1.CellFontBold
                '.CellFontSize = GridFace1.CellFontSize
            Next
        Next
        For n = GridFace1.FixedRows To GridFace1.Rows - 1
            GridFace1.Row = n
            .AddItem ""
            .Row = .Rows - 1
            .RowHeight(n) = GridFace1.RowHeight(n)
            .MergeRow(n) = GridFace1.MergeRow(n)
            For m = 0 To GridFace1.Cols - 1
                .Col = m
                GridFace1.Col = m
                .ColAlignment(m) = GridFace1.ColAlignment(m)
                .TextMatrix(n, m) = GridFace1.TextMatrix(n, m)
                Set .CellPicture = GridFace1.CellPicture
                .CellAlignment = GridFace1.ColAlignment(m)  'GridFace1.CellAlignment
                .CellFontName = GridFace1.CellFontName
                .CellFontSize = GridFace1.CellFontSize
                .CellFontBold = GridFace1.CellFontBold
                .CellFontWidth = GridFace1.CellFontWidth
                .CellFontItalic = GridFace1.CellFontItalic
                .CellFontUnderline = GridFace1.CellFontUnderline
                .CellFontStrikeThrough = GridFace1.CellFontStrikeThrough
                .CellForeColor = GridFace1.CellForeColor
            Next
        Next
        If .Rows < 2 Then
           .Rows = 2
        'Else
        '   .Rows = .Rows - 1
        End If
        On Error Resume Next
        .FixedRows = GridFace1.FixedRows
        .FixedCols = GridFace1.FixedCols
        On Error GoTo 0
    End With
End Sub

Function AskBranchCode(ByRef BranchCode As String, ByRef BranchName As String, Optional ByVal mOnlyOne As Boolean = False) As Boolean
    '''jjjDim mBrCd As String
    '''jjjAskBranchCode = True
    '''jjjmBrCd = BranchCode
    '''jjjLoad frmBranchCode
    '''jjjWith frmBranchCode
        '''jjj.mBranchCode = BranchCode
        '''jjj.mBranchName = BranchName
        '''jjj.mOnlyOne = mOnlyOne
       '''jjj.Show vbModal
        '''jjjIf .mSave = True Then
            '''jjjBranchCode = .mBranchCode
            '''jjjBranchName = .mBranchName
        '''jjjEnd If
    '''jjjEnd With
'''jjj    Unload frmBranchCode
    '''jjjSet frmBranchCode = Nothing
'''jjj    'mRepBranch = BranchCode
'''jjj    If mBrCd = BranchCode Then AskBranchCode = False
End Function

Public Function CheckCrPolicy(ByVal mCode As String, ByVal mDate As Date, mFrm As Form) As Boolean
    Dim mDay As Date, mDay2 As Integer, mrs As New ADODB.Recordset
    '
    CheckCrPolicy = True
    With mrs
        .CursorLocation = adUseClient
        .Open "Select Top 1 DateAdd(d,CrPeriod,DocDate) As mDue, CrPeriod,Type+Srl As mBill from Outstanding Where Code='" + mCode + "' And CharIndex(MainType,'PM JV')=0 And Pending>0 And Flag='D' And Branch='" + Xmain.gsCurBranch + "' Order by DateAdd(d,Crperiod,DocDate)", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .RecordCount > 0 Then
            mDay = !mDue
''            If mDay <= mDate Then ' first warning
''                mDay = DateAdd("d", Fix(!CrPeriod * 20 / 100), !mDue)
''                If mDay <= mDate Then ' Second warning
''                    mDay = DateAdd("d", Fix(!CrPeriod * 35 / 100), !mDue)
''                    If mDay <= mDate Then ' Display final warning
''                        CheckCrPolicy = False
''                        MsgBox "Bill is Already OverDue by 35% of Cr.Period..Can't Sale.." + vbCrLf + "Bill" + !mBill, vbInformation + vbOKOnly
''                        lblRank.BackColor = &H404040    ' Black
''                    Else    ' display Second warning
''                        MsgBox "Bill is Already OverDue by 20% of Cr.Period.." + vbCrLf + "Bill" + !mBill, vbInformation + vbOKOnly
''                        lblRank.BackColor = &HFF&       ' Red
''                    End If
''                Else    ' display first warning
''                    MsgBox "Bill is Already OverDue.." + vbCrLf + "Bill" + !mBill, vbInformation + vbOKOnly
''                    lblRank.BackColor = &H80C0FF    ' Orange
''                End If
''            End If
            If mDay <= mDate Then ' first warning
                mDay = DateAdd("d", Fix(!CrPeriod * 50 / 100), !mDue)
                If mDay <= mDate Then ' Display final warning
                    CheckCrPolicy = False
                    Xmain.gsDbDbf.Execute "Update Master Set Rank=4 Where Code='" + mCode + "'"
                    MsgBox "Bill is Already OverDue by 50% of Cr.Period..Can't Sale.." + vbCrLf + "Bill" + !mBill, vbInformation + vbOKOnly
                    mFrm.lblRank.BackColor = &H404040    ' Black
                Else    ' display Second warning
                    MsgBox "Bill is Already OverDue by 50% of Cr.Period.." + vbCrLf + "Bill" + !mBill, vbInformation + vbOKOnly
                    Xmain.gsDbDbf.Execute "Update Master Set Rank=3 Where Code='" + mCode + "'"
                    mFrm.lblRank.BackColor = &HFF&       ' Red
                End If
            End If
        End If
        .Close
    End With
    Set mrs = Nothing
End Function

Public Function CheckCrPolicyParikh(ByVal mCode As String, ByVal mDate As Date, mFrm As Form) As Boolean
    'Add By Jignesh 24-07-2009 for Parikh
    'Creidt policy same as per careoffice but grace period pick from TfatGracePerd.inf file intead of 50% of Crperiod
    Dim mDay As Date, mDay2 As Integer, mrs As New ADODB.Recordset, mGracePerd As Integer
    Dim mField As String
    mField = Xmain.ReadFile(Xmain.gsAppPath + "\TFATGRACEPERIOD.INF")
    If mField <> "" Then mGracePerd = XStd.FieldOfTable("Addon@A", mField, "Code='" & mCode & "'", , "N")
    CheckCrPolicyParikh = True
    With mrs
        .CursorLocation = adUseClient
        .Open "Select Top 1 DateAdd(d,CrPeriod+" + Trim(Str(mGracePerd)) + ",DocDate) As mDue, CrPeriod,Type+Srl As mBill from Outstanding Where Code='" + mCode + "' And CharIndex(MainType,'PM JV')=0 And Pending>0 And Flag='D' And Branch='" + Xmain.gsCurBranch + "' Order by DateAdd(d,Crperiod,DocDate)", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .RecordCount > 0 Then
            mDay = !mDue
            If mDay <= mDate Then
                CheckCrPolicyParikh = False
                MsgBox "Bill is Already of Cr.Period+Grace Period..Can't Sale.." + vbCrLf + "Bill" + !mBill, vbInformation + vbOKOnly
            End If
        End If
        .Close
    End With
    Set mrs = Nothing
End Function

Public Function CheckDocCond(ByVal mDocCond As String) As Boolean
    Dim mArr() As String, mCN As Integer
    CheckDocCond = True
    If mDocCond = "" Then Exit Function
    mArr = Split(mDocCond, "^")
    For mCN = 0 To UBound(mArr)
        If Trim(mArr(mCN)) <> "" Then
            ' the condition is converted into an equation, which can be understood by the EqsnBreakup Function
            ' the value returned will be a string ("True" or "False") not logical
            If UCase(xPrint.EqsnBreakUp("~IIF{" + Trim(mArr(mCN)) + ",True,False}", "L")) <> "TRUE" Then
                MsgBox "Document Condition Violation..Access Denied!" & vbCrLf & "Condition: " + mArr(mCN), vbCritical + vbOKOnly
                CheckDocCond = False
            End If
        End If
    Next
End Function

Public Function TodaysPass()
    Dim mDate As Date, m As Integer, mstr As String
    Dim mStr2 As String, n As Long
    mDate = CDate(Format(XStd.FieldOfTable("TfatComp", "LastLoginDate", "Code='" + Xmain.gsCurComp + "'", "N", "D"), "dd/mm/yyyy"))
    If mDate <> CDate(Format(Xmain.gsLoginDate, "dd/mm/yyyy")) Then TodaysPass = "465827039": Exit Function
    TodaysPass = DateDiff("d", DateSerial(1950, 1, 1), mDate)
    mstr = Format(Date, "dddd")
    For m = 1 To Len(mstr)
        n = n + Asc(Mid(mstr, m, 1))
    Next
    n = n * Day(mDate) * Month(mDate)
    TodaysPass = TodaysPass + n
End Function

'Public Sub GetTDSDetails(mFrm As Form, ByVal mTDSCode As String, ByVal mDate As Date)
'    Dim mRs As New ADODB.Recordset
'    With mRs
'        .CursorLocation = adUseClient
'        .Open "Select Top 1 * from TDSRates where Code='" + mTDSCode + "' And EffDate<=" & MmDdYy(mDate) & " Order by EffDate Desc", gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
'        If .EOF = False Then
'            mFrm.lblPercent.Caption = !Tax
'            mFrm.lblSChg.Caption = !SurCharge
'            mFrm.lblCess.Caption = !Cess
'            mFrm.lblshe.Caption = !SHECESS
'            mFrm.lblBal(2).Caption = !LimitFrom
'            mFrm.lblBal(3).Caption = !LimitTo
'        End If
'        .Close
'    End With
'End Sub
'



'Add By Jignesh 12-10-2010 as per Sureshbhai's suggetion
'Care office faced problem in account list searching when master record > 32768
'for that remove xstd.getaccontlist & put GetAccountlist function
'Following function declaration string modified as per xstd.getaccountlist(,,,,,) requirement of ERP
'Public Function GetAccountList(ByVal mString As String, Optional ByVal mFilter As String = "", Optional ByVal mBranch As String = "", Optional mAllowAdd As Boolean = True, Optional ByVal mMainSub As String = "", Optional ByVal mDate As Date, Optional ByVal mShowTick As Boolean = False) As String
'Add By Jignesh 21-02-2011
'Rasna create new server for PIOMA with hwserial no. SPL502, knack packaging is new customer
'As per Sureshbhai's instruction, create this function for define SPL502 in gsLocation = RS
Public Sub GetgsLocation()
    If InStr(Xmain.gsHwSerial, "SPL502") <> 0 Then
    '    Xmain.gsLocation = "RS"
    End If
End Sub

Public Sub PostSaveQueryExecute(mField As String, mFieldValue As String, mEntry As String)
    'Inf File write by
    'mStr = "AccountMaster%Update Master set Name='xxx'+Name where Code='~Code'^Update Master set Name=Name+'xxx' where Code='~Code'^%" _
    '    & "ItemMaster%Update ItemMaster set Name='xxx'+Name where Code='~Code'^Update ItemMaster set Name=Name+'xxx' where Code='~Code'^%" _
    '    & "SalesmanMaster%Update ItemMaster set Name='xxx'+Name where Code='~Code'^Update ItemMaster set Name=Name+'xxx' where Code='~Code'^%"
    
    'AccountMaster
    'SalesmanMaster
    'BrokerMaster
    'Areamaster
    'BOMMaster
    'ItemMaster
    
    If Dir(App.Path + "\TfatPostSaveQuery.Inf") = "" Then Exit Sub
    Dim mstr As String
    
    mstr = Xmain.ReadFile(App.Path + "\TfatPostSaveQuery.Inf")
    If mstr = "" Then Exit Sub
    
    If InStr(mstr, mEntry) <> 0 Then
        mstr = Mid(mstr, InStr(mstr, mEntry))
        If InStr(mstr, "%") <> 0 Then
            mstr = Mid(mstr, InStr(mstr, "%") + 1)
            If InStr(mstr, "%") <> 0 Then
                mstr = Mid(mstr, 1, InStr(mstr, "%") - 1)
            End If
        End If
    End If
    
    Dim mArr() As String, mCN As Integer, n As Integer, mArrField() As String, mArrFieldValue() As String
    mArr = Split(mstr, "^")
    mArrField = Split(mField, "^")
    mArrFieldValue = Split(mFieldValue, "^")
    For mCN = 0 To UBound(mArr)
        mstr = Trim(mArr(mCN))
        If mstr <> "" Then
            mstr = Replace(mstr, "~YearCode", Xmain.gsYearCode)
            mstr = Replace(mstr, "~Branch", Xmain.gsCurBranch)
            For n = 0 To UBound(mArrField)
                mstr = Replace(mstr, mArrField(n), mArrFieldValue(n))
            Next
            
            On Error GoTo mError
            Xmain.gsDbDbf.Execute mstr
mError:
            Err.Clear
        End If
    Next
End Sub
Public Function GetRateAbove(mName As String) As String
    If Dir(App.Path + "\TfatContractorExtra.Inf") = "" Then Exit Function
    Dim mArr() As String, mTName As String
    'TfatGTToStore.Inf wrte --> Type^000023~000024~100002%Type2^100020~100021~%
    GetRateAbove = ""
    mTName = ReadFile(App.Path + "\TfatContractorExtra.Inf", "")
    If InStr(mTName, mName) <> 0 And mName <> "" Then
        mTName = Mid(mTName, InStr(mTName, mName + "^") + Len(mName))
        mTName = Mid(mTName, 1, InStr(mTName, "%") - 1)
         
        mArr = Split(mTName, "~")
        Dim i As Integer
        For i = 0 To UBound(mArr())
            GetRateAbove = GetRateAbove + mArr(i)
        Next
    End If
    If GetRateAbove <> "" Then GetRateAbove = Mid(GetRateAbove, 2, Len(GetRateAbove))
End Function
Public Function GetRate(mName As String) As String
    If Dir(App.Path + "\TfatContractor.Inf") = "" Then Exit Function
    Dim mArr() As String, mTName As String
    'TfatGTToStore.Inf wrte --> Type^000023~000024~100002%Type2^100020~100021~%
    GetRate = ""
    mTName = ReadFile(App.Path + "\TfatContractor.Inf", "")
    If InStr(mTName, mName) <> 0 And mName <> "" Then
        mTName = Mid(mTName, InStr(mTName, mName + "^") + Len(mName))
        mTName = Mid(mTName, 1, InStr(mTName, "%") - 1)
         
        mArr = Split(mTName, "~")
        Dim i As Integer
        For i = 0 To UBound(mArr())
            GetRate = GetRate + mArr(i)
        Next
    End If
    If GetRate <> "" Then GetRate = Mid(GetRate, 2, Len(GetRate))
End Function

Public Function ReadFile(ByVal xFile As String, xPath As String) As String
'    ReadFile = ""
'    Dim MyChar
'    MyChar = ""
'    On Error GoTo mfilenotfound
'    Open xPath + xFile For Input As #1 ' Open file.
'    Do While Not EOF(1)   ' Loop until end of file.
'        MyChar = Input(1, #1)   ' Get one character.
'        ReadFile = ReadFile + MyChar
'        Debug.Print MyChar
'    Loop
'    Close #1   ' Close file.
'mfilenotfound:
'    ReadFile = ""
    
    If Dir(xPath + xFile, vbHidden) = "" Then Exit Function
    Open xPath + xFile For Input As #1
    On Error Resume Next    ' to avoid input past eof error
    Input #1, ReadFile
    On Error GoTo 0
    Close #1
End Function

Public Function ReadFile1(ByVal xFile As String, xPath As String) As String
    ReadFile1 = ""
    Dim MyChar
    MyChar = ""
    On Error GoTo mfilenotfound
    Open xPath + xFile For Input As #1 ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
        MyChar = Input(1, #1)   ' Get one character.
        ReadFile1 = ReadFile1 + MyChar
        Debug.Print MyChar
    Loop
    Close #1   ' Close file.
mfilenotfound:
  '  ReadFile1 = ""
    
 
End Function

